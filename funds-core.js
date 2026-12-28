(function(root,factory){if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'),require('./funds-total-validation.js'));else root.FundsCore=factory(root.XLSX,root.FundsTotalValidation);})(typeof globalThis!=='undefined'?globalThis:this,function(X,FundsTotalValidation){
'use strict';
const PEOPLE=['李奇','徐英','邢芳芳','操思敏','孙立柱'];
const PAYMENT_HEADERS=['对接人','供应商全称','付款主体','合同编号','本次申请付款金额','付款事由','应付时间','账期'];
const NORMAL_HEADERS=[...PAYMENT_HEADERS,'登记月份','预估时间','开票时间','开票金额','OA合同编号','合同总金额','已付金额','是否结清','剩余金额','是否谈判付款','是否提交付款申请单','申请日期','提交时间汇总','当前节点','未操作者','流程状态','申请人','流程编号','是否对账','申请付款的日期'];
const ADDED_HEADERS=['是否提交付款申请单','当前节点','未操作者','流程状态','申请人','流程编号'];
const SUPPLEMENT_HEADERS=['对公付款0A流程号','付款主体','单据号【财务应付单】'];
const NORMAL_HIDDEN_HEADERS=['OA合同编号','合同总金额','是否对账'];
const REVIEW_HEADERS=['付款类别','供应商名称','付款主体','申请付款金额','是否提交付款申请单','核对说明','来源文件','来源工作表','来源行号','跟单员'];
const PROGRESS_HEADERS=['申请日期','付款来源','跟单员','供应商名称','付款主体','对公付款OA号','申请付款金额','应付时间','当前节点','未操作者','流程状态','申请人','是否已付款'];
const NEGOTIATED_SUMMARY_HEADERS=['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','申请纸质单日期','是否申请纸质单','是否已付款'];
const OUTPUT_SHEETS=['谈判付款','谈判付款付款表付款节奏','正常付款','付款申请核对','付款进度整理'];
const TOTAL_VALIDATION_HEADERS=FundsTotalValidation.HEADERS;
function outputSheetPlan(names,selected){
 if(!names.includes(selected))throw Error('未找到选中的谈判付款工作表');
 const used=new Set([...names,...OUTPUT_SHEETS].map(name=>name.toLowerCase()));
 const retained=names.filter(name=>name!==selected&&name!=='总额校验核对'&&!OUTPUT_SHEETS.slice(1).includes(name)).map(sourceName=>{
  let name=sourceName;
  if(name==='谈判付款'){
   name='谈判付款（原表）';let suffix=2;
   while(used.has(name.toLowerCase()))name='谈判付款（原表'+suffix+++'）';
   used.add(name.toLowerCase());
  }
  return {name,sourceName};
 });
 return [...OUTPUT_SHEETS.map((name,i)=>({name,sourceName:i===0?selected:names.includes(name)?name:null})),...retained];
}
const FLOW_FIELDS=['当前节点','未操作者','流程状态','申请人'];
const OA_FIELDS=['流程编号','收款单位','付款金额',...FLOW_FIELDS];
const OA_PROGRESS_FIELDS=['签字意见','业务所属公司'];
const DATE_FORMAT='yyyy"年"m"月"d"日"';
const norm=v=>String(v??'').normalize('NFKC').replace(/\s+/g,'').trim();
function applicationClass(raw){
 const label=norm(raw).replace(/[－—]/g,'-');
 const classes={
  '谈判付款':['谈判付款','谈判付款表'],
  '正常付款':['正常付款','资金台账'],
  '谈判付款-谈判付款表':['谈判付款','谈判付款表'],
  '正常付款-谈判付款表':['正常付款','谈判付款表'],
  '正常付款-正常对账表':['正常付款','资金台账']
 };
 const entry=Object.hasOwn(classes,label)?classes[label]:null;return entry?{label,kind:entry[0],source:entry[1]}:null;
}
// User-confirmed supplier alias; canonicalize matching keys without rewriting source names.
const supplierKey=v=>{const name=norm(v);return name==='中山荣杰医疗器器材工业有限公司'?'中山荣杰医疗器械工业有限公司':name;};
const str=v=>String(v??'').trim();
const empty=()=>({t:'s',v:''});
const cell=v=>({t:typeof v==='number'?'n':'s',v:v??''});
const clone=c=>c?{...c}:empty();
function paymentTerms(c){
 const text=String(c?.v??'').normalize('NFKC').trim();
 if(/^\d+(?:\.0+)?$/.test(text)&&Number.isSafeInteger(Number(text)))return cell('票到'+Number(text)+'天');
 return {t:typeof c?.v==='number'?'n':'s',v:c?.v??'',...(c?.z?{z:c.z}:{})};
}
const aliases={月份:'登记月份',所属月份:'登记月份',供应商:'供应商名称',供应商全称:'供应商名称',对公付款OA流程号:'对公付款0A流程号',付款OA号:'对公付款0A流程号',合同编号:'对公付款0A流程号',应付时间:'应付款时间',已付款金额:'已付金额',剩余付款金额:'剩余金额',合同号:'OA合同编号',合同金额:'合同总金额',本次申请付款金额:'申请付款金额','OA-申请付款金额':'申请付款金额',付款事由:'摘要'};
const canonical=v=>aliases[norm(v)]||norm(v);
const normalKey=h=>h==='对接人'?'跟单员':canonical(h);
const OWNER_HEADERS=['对接人','跟单员','采购跟单员','创跟单员'];
const BATCH_HEADERS=['谈判明细','分批总金额','核对'];
const NORMAL_ESTIMATE_HEADERS=['预估时间','预估付款时间','预估付款月份'];
// These inputs belong only to ledger dates; keep negotiated manual columns unmanaged.
const relevant=new Set([...NORMAL_HEADERS.filter(h=>h!=='预估时间').map(canonical),...OWNER_HEADERS,...ADDED_HEADERS,...BATCH_HEADERS,'单据号【财务应付单】','付款分类','申请日期','备注','创建人','流程编号','流程编码','核对说明']);
const entity=v=>({'浙江迈德斯特医疗器械科技有限公司':'迈德斯特','杭州国源养老科技有限公司':'国源'}[norm(v)]||norm(v));
const {USD_FORMAT}=FundsTotalValidation;
function currency(c){
 if(!c||c.t==='e'||c.v==null||c.v==='')return '';
 // Excel uses [$-409] for a locale, [$$-409] for dollars and [$¥-804] for yuan.
 const format=str(c.z).replace(/\[\$([^\]]*)\]/g,(_,tag)=>tag.split('-')[0]);
 const shown=norm(typeof c.v==='string'?c.v:c.w).toUpperCase();
 if(/^[+(-]?(?:US\$|\$|USD|美元)(?:[+-]?\d|$)|\d(?:美元|USD|\$)\)?$/.test(shown))return 'USD';
 if(/^(?:人民币|RMB|CNY)$|[¥￥]/.test(shown))return 'CNY';
 if(/\$|USD|美元/i.test(format))return 'USD';
 return /[¥￥]|CNY|RMB|人民币/i.test(format)?'CNY':'';
}
const usd=r=>r.currency==='USD';
const sameCurrency=(a,b)=>usd(a)===usd(b);
const currencyConflict=r=>['已付金额','剩余金额'].some(h=>{
 const unit=currency(r.values[h]);return unit&&(unit==='USD')!==usd(r);
});
const supplierCurrencyKey=(name,r)=>JSON.stringify([name,usd(r)]);
function money(c,expectedCurrency){
 if(c?.t==='e'||(c?.f&&(c.v==null||c.v==='')))return {invalid:true};
 let v=c?.v;if(v==null||v==='')return {blank:true};
 if(expectedCurrency!==undefined){
  const unit=currency(c);
  if(unit&&(unit==='USD')!==(expectedCurrency==='USD'))return {invalid:true,currencyConflict:true};
 }
 if(typeof v==='number'){
  if(!Number.isFinite(v)||Math.abs(v)>Number.MAX_SAFE_INTEGER/100)return {invalid:true};
  const n=Math.round(v*100);if(Math.abs(v*100-n)>0.00001)return {invalid:true};return {cents:BigInt(n)};
 }
 let text=str(v).normalize('NFKC').replace(/\s/g,'');if(/^\(.*\)$/.test(text))text='-'+text.slice(1,-1);
 if(/\$|USD|美元/i.test(text)){
  text=text.replace(/^([+-]?)(?:US\$|\$|USD|美元)|(?:美元|USD|\$)$/i,'$1');
  if(!/^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?$/.test(text))return {invalid:true};
 }
 text=text.replace(/[￥¥,]/g,'');
 if(!/^[+-]?\d+(?:\.\d{1,2})?$/.test(text))return {invalid:true};
 const negative=text.startsWith('-'),parts=text.replace(/^[+-]/,'').split('.');const cents=(BigInt(parts[0])*100n+BigInt((parts[1]||'').padEnd(2,'0')))*(negative?-1n:1n);
 return cents>BigInt(Number.MAX_SAFE_INTEGER)||cents< -BigInt(Number.MAX_SAFE_INTEGER)?{invalid:true}:{cents};
}
const amountCell=(n,unit)=>({t:'n',v:Number(n)/100,z:unit==='USD'?USD_FORMAT:'0.00'});
const centsText=(n,unit)=>{const a=n<0n?-n:n;return (n<0n?'-':'')+(unit==='USD'?'$':'')+(a/100n)+'.'+String(a%100n).padStart(2,'0');};
const amountText=(c,unit)=>{const n=money(c).cents;return n===undefined?str(c?.w??c?.v)||'金额为空':centsText(n,currency(c)||unit);};
function formatReviewText(value){return str(value).split(/[\r\n]+/).flatMap(line=>line.startsWith('核对范围：')?[line]:line.split(/(?<=[；。])/u)).map(str).filter(Boolean).map((part,i)=>(i+1)+'、'+part).join('\n');}
function codes(v,ap=false){const s=str(v).normalize('NFKC').toUpperCase();return [...new Set(s.match(ap?/AP\d+/g:/[A-Z][A-Z0-9]*(?:-[A-Z0-9]+)*\d[A-Z0-9-]*/g)||[])];}
const identifiersConflict=(a,b)=>a.length>0&&b.length>0&&(a.length!==b.length||a.some(v=>!b.includes(v)));
function settled(v){const n=norm(v);return ['是','结清','已结清','承兑结清'].includes(n)?'是':['否','未结清'].includes(n)?'否':n;}
function date(c,date1904,month=false){
 if(!c||c.v==null||c.v==='')return empty();
 if(c.t==='e'||(c.f&&c.v==null))return {...cell(c.w||'公式结果不可用'),invalid:true};
 let parts;
 if(typeof c.v==='number')parts=X.SSF.parse_date_code(c.v,{date1904});
 else if(c.v instanceof Date)parts={y:c.v.getFullYear(),m:c.v.getMonth()+1,d:c.v.getDate()};
 else{const m=str(c.v).match(/^(\d{4})[年./-](\d{1,2})(?:[月./-](\d{1,2})日?)?(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?$/);if(m&& (m[3]||month))parts={y:+m[1],m:+m[2],d:+(m[3]||1)};}
 if(!parts)return {...cell(c.v),invalid:true};
 const t=Date.UTC(parts.y,parts.m-1,parts.d),d=new Date(t);
 if(parts.y<1900||parts.y>9999||d.getUTCFullYear()!==parts.y||d.getUTCMonth()+1!==parts.m||d.getUTCDate()!==parts.d)return {...cell(c.v),invalid:true};
 let serial=(t-Date.UTC(1899,11,30))/86400000;if(serial<61)serial--;
 return {t:'n',v:serial,z:month?'yyyy"年"m"月"':DATE_FORMAT};
}
function parsePaymentDate(raw){
 if(typeof raw!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(raw))return null;
 const parsed=date(cell(raw),false);return !parsed.invalid&&parsed.t==='n'?parsed:null;
}
function normalDueDate(c,date1904){
 const parsed=date(c,date1904);
 if(!parsed.invalid&&parsed.t==='n'){
  const parts=X.SSF.parse_date_code(parsed.v);
  if(parts.d>25)parsed.v-=parts.d-25;
 }
 return parsed;
}
function paymentWeek(c,date1904,weeksBefore=0){
 const parsed=date(c,date1904);
 if(parsed.invalid||parsed.v===''||c?.t==='e')return cell('日期待确认');
 const parts=X.SSF.parse_date_code(parsed.v),start=new Date(Date.UTC(parts.y,parts.m-1,parts.d));
 start.setUTCDate(start.getUTCDate()-(start.getUTCDay()+6)%7-weeksBefore*7);
 return cell(String(start.getUTCFullYear()).padStart(4,'0')+'/'+String(start.getUTCMonth()+1).padStart(2,'0')+'/'+String(start.getUTCDate()).padStart(2,'0')+'周');
}
function submissionDates(c,date1904){
 if(c?.t==='e'||(c?.f&&(c.v==null||c.v==='')))return null;
 if(!c||c.v==null||c.v==='')return [];
 const parts=typeof c.v==='string'?c.v.split(/[、,，;；\n]+/).map(str).filter(Boolean):[c.v];
 const values=[];
 for(const part of parts){const d=date({v:part},date1904);if(d.invalid||d.v==='')return null;values.push(X.SSF.format('yyyy-mm-dd',d.v));}
 return values;
}
// Dates come only from this upload's matched applications, never retained submission state.
function applicationDateCell(matched){
 const valid=new Map(),other=new Set();
 for(const r of matched){
  const source=r.values['申请日期'],d=date(source,r.date1904);
  if(!d.invalid&&d.v!=='')valid.set(d.v,d);
  else other.add(source?.v==null||source.v===''?'日期未填写':'日期待核对：'+str(source.w??source.v).replace(/[\r\n]+/g,' '));
 }
 const dates=[...valid].sort((a,b)=>a[0]-b[0]);
 if(dates.length===1&&!other.size)return dates[0][1];
 return cell([...dates.map(([,d])=>X.SSF.format(DATE_FORMAT,d.v)),...other].join('；'));
}
function applicationEvent(record,header){
 const source=record.values[header],raw=str(source?.w??source?.v).replace(/[\r\n]+/g,'；'),payment=header==='是否已付款';
 const unknown={state:'unknown',text:'未记录'};
 if(source?.t==='e'||source?.f&&(source.t==='z'||source.v==null||source.v===''))return {state:'invalid',text:'待核对：'+(raw||'公式结果不可用')};
 if(source?.v==null||source.v==='')return unknown;
 const status=norm(source.v);
 if(status==='是'||(payment&&status==='已付款'))return {state:'done',text:(payment?'已付款':'已备注')+'，时间未填'};
 if(status==='否')return {state:'no',text:payment?'未付款':'未备注'};
 const parsed=date(source,record.date1904);
 if(parsed.invalid||parsed.v==='')return {state:'invalid',text:'待核对：'+raw};
 let time='';
 if(typeof source.v==='number'){
  const parts=X.SSF.parse_date_code(source.v,{date1904:record.date1904});
  if(parts&&(parts.H||parts.M||parts.S))time=' '+[parts.H,parts.M,...(parts.S?[parts.S]:[])].map(n=>String(n).padStart(2,'0')).join(':');
 }else if(source.v instanceof Date){
  if(source.v.getHours()||source.v.getMinutes()||source.v.getSeconds())time=' '+[source.v.getHours(),source.v.getMinutes(),...(source.v.getSeconds()?[source.v.getSeconds()]:[])].map(n=>String(n).padStart(2,'0')).join(':');
 }else{
  const stamp=str(source.v).match(/\s+(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if(stamp){if(+stamp[1]>23||+stamp[2]>59||+(stamp[3]||0)>59)return {state:'invalid',text:'待核对：'+raw};time=' '+stamp.slice(1).filter(v=>v!==undefined).map(n=>n.padStart(2,'0')).join(':');}
 }
 return {state:'done',text:X.SSF.format(DATE_FORMAT,parsed.v)+time,sort:parsed.v+time,month:X.SSF.format('yyyy-mm',parsed.v)};
}
function submissionSummary(matched){
 return cell(matched.map((r,i)=>{
  const d=date(r.values['申请日期'],r.date1904),valid=!d.invalid&&d.v!=='';
  const label=valid?X.SSF.format('yyyy-mm-dd',d.v):str(r.values['申请日期']?.w??r.values['申请日期']?.v)||'日期为空';
  return {sort:valid?label:'\uffff',i,text:label+'-'+amountText(r.values['申请付款金额'],r.currency)};
 }).sort((a,b)=>a.sort.localeCompare(b.sort)||a.i-b.i).map(r=>r.text).join('\n'));
}
function applicationBatch(text){
 const match=norm(text).match(/第([0-9零〇一二两三四五六七八九十百]+)批/);
 if(!match)return '';
 if(/^\d+$/.test(match[1]))return String(Number(match[1]));
 let total=0,digit=0;const digits='零一二三四五六七八九';
 for(const char of match[1].replace(/两/g,'二').replace(/〇/g,'零')){
  if(char==='十'||char==='百'){total+=(digit||1)*(char==='十'?10:100);digit=0;}
  else digit=digits.indexOf(char);
 }
 return String(total+digit);
}
function cashierPayments(record){
 const source=record.values['签字意见'];
 if(source?.t==='e'||source?.f&&(source.v==null||source.v===''))return [];
 const text=str(source?.v).normalize('NFKC').replace(/\r\n?/g,'\n'),events=[];
 for(const match of text.matchAll(/\[([^\]\n]+)\]([\s\S]*?)(?=\[[^\]\n]+\]|$)/g)){
  if(norm(match[1])!=='出纳执行')continue;
  const block=match[2].trim(),stamp=block.match(/(?:^|\n)([^\n]+?)\s+(\d{4}[-/]\d{1,2}[-/]\d{1,2})\s+(\d{1,2}):(\d{2}):(\d{2})\s*$/);
  if(!stamp||date(cell(stamp[2])).invalid||+stamp[3]>23||+stamp[4]>59||+stamp[5]>59){
   if(block)events.push({key:JSON.stringify(['unparsed',norm(block)]),time:'时间待核对',operator:'出纳',opinion:block,cents:undefined,source:record.source});
   continue;
  }
  const opinion=block.slice(0,stamp.index).trim();if(!opinion)continue;
  // Only a cashier's single explicit payment is evidence; plans and cumulative totals are not.
  const amount=opinion.match(/^(?:(?:本次)?(?:已|实际)?(?:部分)?(?:支付|付款)|(?:本次)?实付)(?:金额)?\s*[:：]?\s*(?:人民币|RMB|CNY|[￥¥]|US\$|\$|USD|美元)?\s*(\d+(?:,\d{3})*(?:\.\d{1,2})?)\s*(?:元(?:人民币)?|人民币|美元|USD)?\s*[。.!！]?$/i);
  const cents=amount?money(cell(amount[1])).cents:undefined;
  const unit=/\$|USD|美元/i.test(opinion)?'USD':/人民币|RMB|CNY|[￥¥]|元/i.test(opinion)?'CNY':record.currency;
  const time=stamp[2].replace(/\//g,'-')+' '+stamp.slice(3,6).map(s=>s.padStart(2,'0')).join(':'),operator=str(stamp[1]);
  events.push({key:JSON.stringify([time,operator,norm(opinion)]),time,operator,opinion,currency:unit,cents:cents>0n?cents:undefined,source:record.source});
 }
 return events;
}
function batchCommentPayment(source,amount){
 const lines=[...new Set((source?.c||[]).flatMap(c=>str(c.t).normalize('NFKC').split(/\r?\n/)).map(str).filter(Boolean))];
 const manualConfirmed=lines.some(line=>{
  const match=line.match(/^付款时间\((?:付款节奏跟进|资金整理)\):\s*(\d{4}[年/.-]\d{1,2}[月/.-]\d{1,2}日?)\s*[-—]?\s*(?:已)?(?:支付|付款)$/);
  return !!match&&!date(cell(match[1])).invalid;
 });
 const hasPaymentNote=lines.some(line=>/^付款时间\((?:付款节奏跟进|资金整理)\):/.test(line)&&!line.endsWith(':未记录'));
 const paid=[],conflicts=[],applicationDates=[],pendingDates=[];
 for(const line of lines){
  const stamp=line.match(/^申请日期\((?:付款节奏跟进|资金整理)\):(.+)$/);
  if(stamp){
   const raw=stamp[1].replace(/\(批次归属待核对\)$/,'');
   const dates=submissionDates(cell(raw))||[];
   if(manualConfirmed||raw===stamp[1])applicationDates.push(...dates);
   else if(!hasPaymentNote)pendingDates.push(...dates);
   continue;
  }
  if(/^(?:批次|OA备注时间|付款时间)\((?:付款节奏跟进|资金整理)\):/.test(line))continue;
  const text=norm(line).replace(/^(?:(?:\d{4}[年/.-])?\d{1,2}[月/.-]\d{1,2}日?)[-—:：,，]*/,'').replace(/^(?:经)?(?:财务|出纳)?(?:核实|确认)[-—:：,，]*/,'');
  if(/未支付|未付款|未付清|未到账|支付失败|付款失败|退汇|撤回|退款|退回|冲正|作废|部分(?:已)?(?:支付|付款)/.test(text)){conflicts.push(line);continue;}
  const match=text.match(/^(?:本批|本次)?(?:已支付|已付款|已付清)(?:完成|成功)?(?:[:：]?(?:人民币|[￥¥])?(-?[\d,]+(?:\.\d+)?)元?)?[。.!！]*$/);
  if(match){if(match[1]&&money(cell(match[1])).cents!==amount)conflicts.push(line);else paid.push(line);}
 }
 return {paid:paid.length>0&&!conflicts.length,conflict:conflicts.length>0,text:[...new Set([...paid,...conflicts])].join('；'),applicationDates,pendingDates,manualConfirmed};
}
function table(input,sheetName,required,ignoredHeaders=[],optionalHeaders=[],monthHeaderLayout=false,paymentHeaders=false){
 let sheet=input.book.Sheets[sheetName];if(!sheet)throw Error(input.name+'：缺少工作表 '+sheetName);
 // WPS can extend !ref to XFD solely because of formatting. Keep all real values/formulas.
 const points=Object.keys(sheet).filter(a=>/^[A-Z]+[1-9]\d*$/.test(a)&&(sheet[a]?.f||sheet[a]?.v!==null&&sheet[a]?.v!==undefined&&sheet[a]?.v!=='')).map(a=>X.utils.decode_cell(a));
 const range=points.reduce((range,p)=>({s:{r:Math.min(range.s.r,p.r),c:Math.min(range.s.c,p.c)},e:{r:Math.max(range.e.r,p.r),c:Math.max(range.e.c,p.c)}}),{s:points[0]||{r:0,c:0},e:points[0]||{r:0,c:0}});
 if((range.e.r-range.s.r+1)*(range.e.c-range.s.c+1)>2000000)throw Error(sheetName+'：数据范围过大');
 let headerRow=-1,headerTopRow=null,map,headers;
 if(monthHeaderLayout)for(let r=range.s.r;r<Math.min(range.e.r,range.s.r+29);r++){
  const merges=sheet['!merges']||[],vertical=merges.filter(m=>m.s.r===r&&m.e.r===r+1&&m.s.c===m.e.c);
  if(!required.every(key=>vertical.some(m=>canonical(sheet[X.utils.encode_cell(m.s)]?.v)===key)))continue;
  const copied={...sheet},conflicts=[];
  for(const merge of vertical){
   const upper=sheet[X.utils.encode_cell(merge.s)],address=X.utils.encode_cell(merge.e),lower=sheet[address];
   if(lower?.f||lower?.t==='e'||norm(lower?.v)&&norm(lower.v)!==norm(upper?.v))conflicts.push(address);
   copied[address]=clone(upper);
  }
  const columns=FundsTotalValidation.selectColumns({sheet:copied,range,headerRow:r+1,date1904:!!input.book.Workbook?.WBProps?.date1904});
  if(!columns.dateColumns.length)continue;
  const banded=columns.dateColumns.every(c=>{
   const merge=merges.find(m=>m.s.r===r&&m.e.r===r&&m.s.c<=c&&m.e.c>=c),upper=sheet[X.utils.encode_cell({r,c:merge?.s.c??c})];
   const parsed=date(copied[X.utils.encode_cell({r:r+1,c})],!!input.book.Workbook?.WBProps?.date1904);
   return upper?.t!=='e'&&!(upper?.f&&(upper.t==='z'||upper.v==null||upper.v===''))&&FundsTotalValidation.isMonthBandLabel(upper?.v)&&!parsed.invalid&&parsed.v!=='';
  });
  if(banded){if(conflicts.length)throw Error(sheetName+'：双层表头合并范围内 '+conflicts.join('、')+' 含不同内容或公式，请核实后重新上传');sheet=copied;headerTopRow=r;break;}
 }
 for(let r=headerTopRow===null?range.s.r:headerTopRow+1;r<=Math.min(range.e.r,range.s.r+29);r++){
  const cells=Array.from({length:range.e.c+1},(_,c)=>sheet[X.utils.encode_cell({r,c})]);
  const explicitOA=cells.some(cc=>norm(cc?.v)!=='合同编号'&&canonical(cc?.v)==='对公付款0A流程号');
  const standardPayment=paymentHeaders&&PAYMENT_HEADERS.every((h,c)=>norm(cells[c]?.v)===h);
  const h={},hs=[];for(let c=0;c<cells.length;c++){
   const cc=cells[c],name=norm(cc?.v);
   // Old manual contract columns are not payment OA fields. In our output only D is the renamed OA field.
   const key=name==='合同编号'&&(!paymentHeaders||explicitOA||standardPayment&&c!==3)?name:canonical(cc?.v);
   hs.push(str(cc?.w??cc?.v));if(!ignoredHeaders.includes(key)&&(required.includes('流程编号')?OA_FIELDS.includes(key)||OA_PROGRESS_FIELDS.includes(key):relevant.has(key)||optionalHeaders.includes(key)))(h[key]??=[]).push(c);
  }
  if(required.every(k=>h[k])){headerRow=r;map=h;headers=hs;break;}
 }
 if(headerRow<0)throw Error(input.name+' / '+sheetName+'：找不到表头，必须包含 '+required.join('、'));
 for(const [key,cols] of Object.entries(map))if(cols.length>1)throw Error(sheetName+'：字段“'+key+'”重复，无法确定来源');
 map=Object.fromEntries(Object.entries(map).map(([k,v])=>[k,v[0]]));
 const records=[],currencyCol=headers.findIndex(h=>['币种','币别','付款币种'].includes(norm(h)));
 for(let r=headerRow+1;r<=range.e.r;r++){
  const values={};for(const [k,c] of Object.entries(map))values[k]=clone(sheet[X.utils.encode_cell({r,c})]);
  const supplier=str(values['供应商名称']?.v),oa=str(values['对公付款0A流程号']?.v),amount=values['申请付款金额']?.v;
  if(required.includes('流程编号')){if(!str(values['流程编号']?.v))continue;}
  else{if(/^(?:合计|总计|小计)$/.test(supplier))continue;if(!supplier&&!oa&&!str(values['流程编码']?.v)&&!str(values['OA合同编号']?.v)&&(amount==null||amount===''))continue;}
  let unit=currency(values['申请付款金额']||values['付款金额'])||(currencyCol>=0?currency(sheet[X.utils.encode_cell({r,c:currencyCol})]):'');
  if(!unit&&monthHeaderLayout&&/[-—–:：－]\s*(?:US\$|[$＄]|USD|美元)\s*\d/i.test(str(values['谈判明细']?.v)))unit='USD';
  records.push({id:sheetName+'!'+(r+1),r,values,currency:unit,source:{file:input.name,sheet:sheetName,row:r+1},date1904:!!input.book.Workbook?.WBProps?.date1904,owner:sheetName.replace(/^对账明细[-－—]?/,'')});
 }
 return {sheetName,sheet,range,headerRow,headerTopRow,map,headers,records,name:input.name,date1904:!!input.book.Workbook?.WBProps?.date1904};
}
function oneTable(input,required,optionalHeaders=[]){
 const found=[];for(const name of input.book.SheetNames){try{found.push(table(input,name,required,[],optionalHeaders));}catch(e){if(!e.message.includes('找不到表头'))throw e;}}
 if(found.length!==1)throw Error(input.name+'：'+(found.length?'存在多个可用明细工作表，请只保留本次明细':'未找到包含 '+required.join('、')+' 的工作表'));
 return found[0];
}
function supplierDirectoryTable(input){return oneTable(input,['供应商名称','账期']);}
function applicationTable(input){return oneTable(input,['供应商名称','申请付款金额'],['是否OA备注','是否已付款']);}
function applicationPaymentStats(input){
 const {map,records}=applicationTable(input);
 if(map['是否已付款']===undefined)return null;
 const states=records.map(r=>applicationEvent(r,'是否已付款').state);
 return {total:states.length,paid:states.filter(s=>s==='done').length,blank:states.filter(s=>s==='unknown').length};
}
function unmergeLedgerClassification(parsed){
 const column=parsed.map['是否谈判付款'];if(column===undefined)return parsed;
 const merges=parsed.sheet['!merges']||[],selected=merges.filter(m=>m.e.r>parsed.headerRow&&m.s.c<=column&&m.e.c>=column);
 if(!selected.length)return parsed;
 // Work on a copy: merged followers carry the anchor's classification, not a blank normal-payment flag.
 const sheet={...parsed.sheet,'!merges':merges.filter(m=>!selected.includes(m))};
 for(const merge of selected){
  const label=parsed.name+' / '+parsed.sheetName+'!'+X.utils.encode_range(merge)+'（是否谈判付款）';
  if(merge.s.r<=parsed.headerRow)throw Error(label+'：合并跨越表头和明细，请先核实合并范围后重新上传');
  if(merge.s.c!==column||merge.e.c!==column)throw Error(label+'：合并跨越其他列，请先核实合并范围后重新上传');
  if((merge.e.r-parsed.headerRow)*(parsed.range.e.c+1)>2000000)throw Error(label+'：合并范围过大，请核实源表');
  const anchor=parsed.sheet[X.utils.encode_cell(merge.s)];
  if(anchor?.t==='e'||anchor?.f&&(anchor.t==='z'||anchor.v==null||anchor.v===''))throw Error(label+'：合并首格公式结果不可用，请在源表重算并保存后重新上传');
  for(let r=merge.s.r+1;r<=merge.e.r;r++){
   const address=X.utils.encode_cell({r,c:column}),original=parsed.sheet[address];
   if(original?.f||original?.t==='e'||norm(original?.v)&&norm(original.v)!==norm(anchor?.v))throw Error(label+'：'+address+' 含不同内容或公式，请核实后重新上传，未覆盖原值');
   sheet[address]={...original,t:anchor?.t||'s',v:anchor?.v??''};
  }
 }
 return {...parsed,sheet,records:parsed.records.map(record=>({...record,values:{...record.values,'是否谈判付款':clone(sheet[X.utils.encode_cell({r:record.r,c:column})])}}))};
}
const value=(r,k)=>r.values[k]?.v;
const oas=r=>codes(value(r,'对公付款0A流程号'));
const hasPaymentOA=r=>r.values['对公付款0A流程号']?.t!=='e'&&norm(value(r,'对公付款0A流程号'))!=='';
const recordLabel=r=>`${r.source.file} / ${r.source.sheet} 第 ${r.source.row} 行；${str(value(r,'供应商名称'))}；${str(value(r,'付款主体'))}；申请 ${usd(r)?amountText(r.values['申请付款金额'],r.currency)+'（美元）':str(value(r,'申请付款金额'))}；${str(value(r,'对公付款0A流程号')||value(r,'OA合同编号'))}；${str(value(r,'摘要'))}；财务单 ${str(value(r,'单据号【财务应付单】')||value(r,'备注'))}；合同 ${str(value(r,'OA合同编号'))}`+(r.values['流程编码']?'；流程编码 '+str(value(r,'流程编码')):'');
function negotiatedSheets(book){return (book?.SheetNames||[]).filter(n=>n.includes('谈判付款')&&!OUTPUT_SHEETS.slice(1).includes(n));}
// Reconcile original records independently of application status and later OA supplementation.
function ledgerAmountAudit(negotiated,ledgerTables,targets){
 const invalid=c=>c?.t==='e'||c?.f&&(c.t==='z'||c.v==null||c.v==='');
 const notPay=r=>!invalid(r.values['对公付款0A流程号'])&&norm(value(r,'对公付款0A流程号'))==='不支付';
 const name=r=>invalid(r.values['供应商名称'])?'':supplierKey(value(r,'供应商名称'));
 const describe=(record,table)=>{
  const source=record.values['申请付款金额'],amount=invalid(source)?{}:money(source);
  return {record,table,cents:amount.cents!==undefined&&amount.cents>=0n?amount.cents:undefined};
 };
 const sum=rows=>{
  if(rows.some(row=>row.cents===undefined))return null;
  const total=rows.reduce((total,row)=>total+row.cents,0n);
  return total<=BigInt(Number.MAX_SAFE_INTEGER)?total:null;
 };
 const details=(label,entries)=>{
  const groups=new Map();
  for(const entry of entries){
   const r=entry.record,source=r.source,key=JSON.stringify([source.file,source.sheet]),address=X.utils.encode_cell({r:r.r,c:entry.table.map['申请付款金额']});
   if(!groups.has(key))groups.set(key,{file:source.file,refs:[]});
   groups.get(key).refs.push(source.sheet+'!'+address+'='+
    (entry.cents===undefined?'金额为空、异常或公式结果不可用':centsText(entry.cents,r.currency)));
  }
  return [...groups.values()].map(group=>'\n'+label+'：'+group.file+' / '+group.refs.join('、')).join('');
 };
 const allLedger=ledgerTables.flatMap(table=>table.records.map(record=>({...describe(record,table),
  invalidType:table.map['是否谈判付款']===undefined||invalid(record.values['是否谈判付款'])||!['是','否',''].includes(norm(value(record,'是否谈判付款'))),
  negotiated:norm(value(record,'是否谈判付款'))==='是'})));
 const suppliers=new Map();
 for(const record of negotiated.records){if(!name(record))continue;const key=supplierCurrencyKey(name(record),record);if(!suppliers.has(key))suppliers.set(key,[]);suppliers.get(key).push(describe(record,negotiated));}
 const reviews=[],balancedForPaid=new Set();
 for(const [supplier,sourceRows]of suppliers){
  const entries=sourceRows.filter(row=>!notPay(row.record)),excluded=sourceRows.filter(row=>notPay(row.record));
  if(!entries.length)continue;
  const first=entries[0].record,related=allLedger.filter(row=>name(row.record)===name(first)),sameUnit=related.filter(row=>sameCurrency(first,row.record)),invalidTypes=sameUnit.filter(row=>row.invalidType);
  const parts=sameUnit.filter(row=>!row.invalidType&&row.negotiated&&!notPay(row.record)),excludedParts=sameUnit.filter(row=>!row.invalidType&&row.negotiated&&notPay(row.record));
  if(!parts.length&&!invalidTypes.length&&!related.some(row=>row.negotiated&&!notPay(row.record)))continue;
  const negotiatedTotal=sum(entries),ledgerTotal=sum(parts);
  const unclearExcluded=excluded.length>0&&(sum(excluded)===null||sum(excluded)!==sum(excludedParts));
  const complete=parts.length>0&&!invalidTypes.length&&!unclearExcluded&&negotiatedTotal!==null&&ledgerTotal!==null;
  if(complete&&negotiatedTotal===ledgerTotal){
   if(parts.length>1&&parts.every(row=>{const source=row.record.values['已付金额'],paid=money(source);return !invalid(source)&&(paid.blank||paid.cents!==undefined&&paid.cents>=0n&&paid.cents<=row.cents);}))balancedForPaid.add(supplier);
   continue;
  }
  const reasons=[];
  if(!parts.length)reasons.push('没有可确认的台账谈判款，不能当作零金额');
  if(related.some(row=>row.negotiated&&!sameCurrency(first,row.record)))reasons.push('同供应商存在不同币种，美元与人民币分开核对');
  if(invalidTypes.length)reasons.push('台账分类缺失、异常或公式结果不可用，无法确认完整汇总范围');
  if(unclearExcluded)reasons.push('同供应商含不支付记录，台账未明确区分对应的不支付金额，汇总范围待核对');
  if(negotiatedTotal===null||ledgerTotal===null)reasons.push('金额为空、异常、公式结果不可用或总额超出安全范围，无法核对完整总额');
  const conclusion=complete?'谈判总金额 '+centsText(negotiatedTotal,first.currency)+'，资金台账总金额 '+centsText(ledgerTotal,first.currency)+'，差额（谈判减台账）'+centsText(negotiatedTotal-ledgerTotal,first.currency)+'。':reasons.join('；')+'。';
  const owners=[...new Set([...parts,...invalidTypes].map(row=>row.record.owner).filter(Boolean))];
  reviews.push({target:targets.find(target=>target.record.id===entries[0].record.id),owner:owners.join('、'),totalCents:negotiatedTotal,
   entryIds:entries.map(row=>row.record.id),subjects:[...new Set(entries.map(row=>str(value(row.record,'付款主体'))).filter(Boolean))].join('、'),
   sourceRows:entries.length===1?entries[0].record.source.row:entries.map(row=>row.record.source.row).join('、'),
   message:'台账金额差异核对：'+conclusion+'\n匹配依据：按同一供应商汇总谈判总金额，不逐期匹配；台账只取“是否谈判付款=是”，包含已付和已结清分期，正常付款不计入。逐行合计申请付款金额，不累加合同总金额。'+
    '\n谈判共 '+entries.length+' 行，台账谈判款共 '+parts.length+' 行。'+details('谈判记录',entries)+
    details('台账分期',parts)+details('分类待核对',invalidTypes)+(unclearExcluded?details('不支付来源',excluded):'')+
    '\n需要处理：以资金台账金额为核对基准，复核供应商总额及以上来源；本次保留各期原金额、已付金额、余额和付款计划。'});
 }
 return {reviews,balancedForPaid};
}
function build(inputs,decisions={}){
 for(const role of ['ledger','applications','negotiated','oa'])if(!inputs[role]?.book)throw Error('请上传全部四份文件');
 const candidates=negotiatedSheets(inputs.negotiated.book),selected=inputs.negotiated.sheetName||(candidates.length===1?candidates[0]:'');
 if(!selected||!candidates.includes(selected))throw Error(candidates.length?'请选择包含“谈判付款”的工作表':'未找到名称包含“谈判付款”的工作表');
 const negotiated=table(inputs.negotiated,selected,['供应商名称','申请付款金额'],['提交付款申请单日期','提交时间汇总','付款自然周'],[],true,true);
 const applications=applicationTable(inputs.applications);
 const flow=oneTable(inputs.oa,['流程编号']);
 const supplierDirectory=inputs.supplierDirectory?.book?supplierDirectoryTable(inputs.supplierDirectory):null;
 const ledgerTables=PEOPLE.map(person=>{
  const names=inputs.ledger.book.SheetNames.filter(n=>new RegExp('^对账明细[-－—]?'+person+'(?:\\d{4}|\\d{8})?$').test(norm(n)));
  if(names.length!==1)throw Error('资金台账中'+person+'的对账明细'+(names.length?'存在多个版本':'缺失'));
  const parsed=unmergeLedgerClassification(table(inputs.ledger,names[0],['供应商名称','申请付款金额'],[],NORMAL_ESTIMATE_HEADERS,false,true));for(const record of parsed.records)record.owner=person;return parsed;
 });
 const ledger=ledgerTables.flatMap(t=>t.records),issues=[],updateMap=new Map(),reviewRows=[],highlightReviews=[],highlightedNegotiated=new Set(),highlightedPaid=new Set(),highlightedNormal=new Set(),applicationComments={},batchComments={},applicationBatchMatches={},sourceRedApplications=new Set(),sourceBatchComments=new Map();
 function issue(id,kind,message,rec,choices=[{value:'keep',label:'保留原值'}],multiple=false){
  const requested=Array.isArray(decisions[id])?decisions[id]:[],allowed=new Set(choices.map(c=>c.value));
  const valid=requested.length>0&&requested.every(v=>allowed.has(v))&&new Set(requested).size===requested.length&&(multiple||requested.length===1)&&(!(requested.includes('keep')||requested.includes('not-submitted'))||requested.length===1);
  const answer=valid?requested:[];
  issues.push({id,kind,message,source:rec.source,targetLabel:recordLabel(rec),choices,multiple,resolved:valid,selected:answer});return answer;
 }
 const headerRecord=t=>({source:{file:t.name,sheet:t.sheetName,row:t.headerRow+1},values:{}});
 for(const t of ledgerTables){
  const usesReconciliationDate=norm(t.sheetName).includes('孙立柱')&&t.headers.some(h=>norm(h)==='对账时间');
  const absent=NORMAL_HEADERS.slice(0,NORMAL_HEADERS.indexOf('是否提交付款申请单')+1).map(normalKey).filter(k=>!['跟单员','账期','是否谈判付款','预估时间','应付款时间'].includes(k)&&t.map[k]===undefined&&!(usesReconciliationDate&&k==='开票时间'));
  if(absent.length)issue('headers:'+t.sheetName,'missing-header','缺少字段，输出保留空白：'+absent.join('、'),headerRecord(t));
  if(t.map['是否谈判付款']===undefined)issue('classification-header:'+t.sheetName,'missing-header','缺少“是否谈判付款”列，无法确认正常付款分类；本表暂不纳入正常付款，请补齐台账后重新上传。',headerRecord(t),[{value:'keep',label:'本表暂不纳入正常付款，保留原文件'}]);
 }
 const absentFlow=['收款单位','付款金额',...FLOW_FIELDS].filter(k=>flow.map[k]===undefined);
 if(absentFlow.length)issue('headers:'+flow.sheetName,'missing-header','缺少字段，无法据此自动匹配或更新：'+absentFlow.join('、'),headerRecord(flow));
 const targetCols={...negotiated.map},negHeaders=[...negotiated.headers];
 const batchLayout=BATCH_HEADERS.every(h=>targetCols[h]!==undefined);
 for(const h of [...SUPPLEMENT_HEADERS.filter(h=>h!=='单据号【财务应付单】'),'应付款时间',...ADDED_HEADERS])if(targetCols[h]===undefined){targetCols[h]=negHeaders.length;negHeaders.push(h);updateMap.set(X.utils.encode_cell({r:negotiated.headerRow,c:targetCols[h]}),cell(h));}
 const negotiatedOwnerKey=OWNER_HEADERS.find(h=>targetCols[h]!==undefined)||'对接人';
 // Relocate the authorized fields, retaining every other source column in its relative order.
 const leadingColumns=PAYMENT_HEADERS.map(h=>{
  const key=h==='对接人'?negotiatedOwnerKey:canonical(h);
  if(targetCols[key]===undefined){targetCols[key]=negHeaders.length;negHeaders.push(h);}
  const c=targetCols[key];negHeaders[c]=h;
  updateMap.set(X.utils.encode_cell({r:negotiated.headerRow,c}),cell(h));
  if(negotiated.headerTopRow!==null){
   const merge=(negotiated.sheet['!merges']||[]).find(m=>m.s.c===c&&m.e.c===c&&m.s.r===negotiated.headerTopRow&&m.e.r===negotiated.headerRow);
   if(merge)updateMap.set(X.utils.encode_cell(merge.s),cell(h));
  }
  return c;
 });
 const classification=r=>{
  const supplier=r.values['供应商名称'],amount=money(r.values['申请付款金额']);
  const name=supplier?.t==='e'||(supplier?.f&&(supplier.v==null||supplier.v===''))?'':supplierKey(supplier?.v);
  const cents=amount.cents!==undefined&&amount.cents>=0n?amount.cents:undefined;
  return {name,cents,key:name&&cents!==undefined?JSON.stringify([name,cents.toString(),usd(r)]):''};
 };
 // Prefer the new column even when its value is blank; old files may still use "合同号".
 const applicationOAField=applications.map['流程编码']===undefined?'OA合同编号':'流程编码';
 const applicationIds=record=>{const reference=record.values[applicationOAField];return reference?.t==='e'?[]:codes(reference?.v);};
 // Application exports can lose the number format. Use a single OA and supplier,
 // never the amount alone, to recover a missing USD marker.
 const flowId=r=>norm(value(r,'流程编号')).toUpperCase();
 const payee=r=>r.values['收款单位']?.t==='e'?'':supplierKey(value(r,'收款单位'));
 const currenciesByOA=new Map();
 function rememberCurrency(ids,name,record){
  if(!record.currency||ids.length!==1||!name)return;
  const key=JSON.stringify([ids[0],name]);
  if(!currenciesByOA.has(key))currenciesByOA.set(key,new Set());
  currenciesByOA.get(key).add(record.currency);
 }
 for(const r of [...ledger,...negotiated.records])rememberCurrency(oas(r),supplierKey(value(r,'供应商名称')),r);
 for(const r of flow.records)rememberCurrency([flowId(r)],payee(r),r);
 for(const r of applications.records){
  const ids=applicationIds(r);if(ids.length!==1||r.currency)continue;
  const units=currenciesByOA.get(JSON.stringify([ids[0],supplierKey(value(r,'供应商名称'))]));
  if(units?.size===1&&units.has('USD'))r.currency='USD';
 }
 const applicationTypes=new Map();
 for(const r of applications.records){
  if(applications.map['付款分类']===undefined)continue; // Legacy exports without this column retain their previous matching rules.
  const raw=r.values['付款分类'];let type=raw?.t==='e'||raw?.f&&(raw.t==='z'||raw.v==null||raw.v==='')?'':applicationClass(raw?.v)?.label||'';
  if(!type){
   const original=raw?.t==='e'?raw.w||'Excel错误':raw?.f&&(raw.t==='z'||raw.v==null||raw.v==='')?'公式结果不可用':str(raw?.v)||'空白';
   issue('application-type:'+r.id,'application-classification','申请汇总“付款分类”为“'+original+'”，无法识别。请在来源文件该行填写有效付款分类后重新上传；本次不匹配该申请，不从台账或谈判表推断分类。',r,[{value:'keep',label:'保留源值，本次不匹配此申请'}]);
  }
  applicationTypes.set(r,type);
 }
 const eligibleApplication=(r,normal)=>!applicationTypes.has(r)||applicationClass(applicationTypes.get(r))?.source===(normal?'资金台账':'谈判付款表');
 const applicationNegotiatedIds=new Set(applications.records.filter(r=>applicationClass(applicationTypes.get(r))?.source==='谈判付款表').flatMap(applicationIds));
 const isApplicationNegotiated=r=>oas(r).some(id=>applicationNegotiatedIds.has(id));
 const missingClassification=new Set(ledgerTables.filter(t=>t.map['是否谈判付款']===undefined).map(t=>t.sheetName));
 const normal=[];let negotiatedLedgerRows=0,excludedNormalRows=0;
 for(const r of ledger){
  if(missingClassification.has(r.source.sheet))continue;
  const flag=r.values['是否谈判付款'],type=norm(flag?.v);
  if(flag?.t==='e'||flag?.f&&!type||!['是','否',''].includes(type)){
   issue('classification:'+r.id,'classification','台账“是否谈判付款”为空白或“否”时才纳入正常付款；当前值异常或公式结果不可用，请修正台账后重新上传。',r,[{value:'keep',label:'本次不纳入正常付款，保留原文件'}]);continue;
  }
  if(type==='是'){negotiatedLedgerRows++;continue;}
  const oa=r.values['对公付款0A流程号'];
  if(oa?.t==='e'||oa?.f&&!norm(oa.v)){
   excludedNormalRows++;issue('normal-oa:'+r.id,'formula','台账“对公付款OA流程号”公式结果不可用，不能当作未提交OA；本条暂不纳入正常付款，请在源表重算后重新上传。',r,[{value:'keep',label:'本条暂不纳入正常付款，保留原文件'}]);continue;
  }
  normal.push(r);
 }
 const blank=c=>!c?.f&&c?.t!=='e'&&!norm(c?.v);
 const usable=c=>c?.t!=='e'&&norm(c?.v)!=='';
 const explicitNonpayment=c=>c?.t!=='e'&&!(c?.f&&c.t==='z')&&norm(c?.v)==='不支付';
 const isReapplication=r=>usable(r.values['核对说明'])&&norm(value(r,'核对说明')).includes('重新申请');
 const compatible=(a,b,key)=>{
  const x=a.values[key],y=b.values[key];
  if((!blank(x)&&!usable(x))||(!blank(y)&&!usable(y)))return false;
  if(key==='付款主体')return blank(x)||blank(y)||entity(x.v)===entity(y.v);
  const left=codes(x?.v,key==='单据号【财务应付单】'),right=codes(y?.v,key==='单据号【财务应付单】');
  if((!blank(x)&&!left.length)||(!blank(y)&&!right.length))return false;
  return !identifiersConflict(left,right);
 };
 // Derive responsibility from the ledger tab, never from the OA applicant or creator.
 function ledgerOwner(record,ids=oas(record)){
  const key=classification(record).key;if(!key)return '';
  const matches=ledger.filter(r=>classification(r).key===key&&!identifiersConflict(ids,oas(r))&&compatible(record,r,'付款主体'));
  const owners=[...new Set(matches.map(r=>r.owner))];return owners.length===1?owners[0]:'';
 }
 function reviewOwner(target){return target.normal?target.record.owner:usable(target.values[negotiatedOwnerKey])?str(target.values[negotiatedOwnerKey].v):ledgerOwner(target.record);}
 function indexTerms(records,label){
  const groups=new Map(),source=r=>r.source.file+' / '+r.source.sheet+' 第 '+r.source.row+' 行';
  for(const record of records){
   const supplier=record.values['供应商名称'],original=record.values['账期'];
   if(!usable(supplier)||blank(original))continue;
   const name=supplierKey(supplier.v);
   if(!groups.has(name))groups.set(name,{label,candidates:new Map(),invalid:[]});
   const group=groups.get(name);
   if(!usable(original)){group.invalid.push(source(record));continue;}
   const formatted=paymentTerms(original),key=JSON.stringify([formatted.t,norm(formatted.v)]);
   if(!group.candidates.has(key))group.candidates.set(key,{cell:formatted,sources:[]});
   group.candidates.get(key).sources.push(source(record));
  }
  return groups;
 }
 function chooseTerms(record,group){
  if(!group)return;
  const candidates=[...group.candidates];
  if(candidates.length===1&&!group.invalid.length)return candidates[0][1].cell;
  const choices=[{value:'keep',label:'保留原账期'},...candidates.map(([key,c])=>({value:'terms:'+key,label:String(c.cell.v).replace(/^票到(\d+)天$/,'$1天')}))];
  const message=group.label+'中同一供应商'+(candidates.length>1?'存在不同账期':'的账期公式结果不可用')+'，请核对来源后选择账期。'+(group.invalid.length?' 账期错误或公式结果缺失：'+group.invalid.join('；'):'')+candidates.map(([,c])=>'\n'+String(c.cell.v)+'：'+c.sources.join('；')).join('');
  const chosen=issue('payment-terms:'+record.id,'payment-terms',message,record,choices)[0];
  return candidates.find(([key])=>'terms:'+key===chosen)?.[1].cell;
 }
 const directoryTerms=indexTerms(supplierDirectory?.records||[],'供应商名录'),supplierTerms=indexTerms(ledger,'采购付款台账');
 for(let i=0;i<normal.length;i++){
  const record=normal[i],supplier=record.values['供应商名称'];
  const selected=chooseTerms(record,usable(supplier)?directoryTerms.get(supplierKey(supplier.v)):null);
  if(selected)normal[i]={...record,values:{...record.values,'账期':clone(selected)}};
  else if(issues.some(q=>q.id==='payment-terms:'+record.id&&!q.resolved))normal[i]={...record,paymentTermsPending:true};
 }
 const normalDates=new Map(normal.map(record=>{
  const estimate=normalEstimate({record});
  let applicationDate=normalDueDate(record.values['应付款时间'],record.date1904);
  if(blank(record.values['应付款时间'])&&estimate.t==='n'){
   if(estimate.z==='yyyy"年"m"月"'){
    const parts=X.SSF.parse_date_code(estimate.v);
    applicationDate={t:'n',v:estimate.v-parts.d+25,z:DATE_FORMAT};
   }else applicationDate=normalDueDate(estimate,false);
  }
  return [record.id,{estimate,week:paymentWeek(applicationDate,false,1)}];
 }));
 // Sort before assigning output row numbers so formulas and highlights follow their records.
 normal.sort((a,b)=>{
  const left=normalDates.get(a.id).week.v,right=normalDates.get(b.id).week.v;
  return (left==='日期待确认')-(right==='日期待确认')||left.localeCompare(right);
 });
 const normalObjects=normal.map((r,i)=>({record:r,normal:true,index:i,missingOA:blank(r.values['对公付款0A流程号']),sourceOA:clone(r.values['对公付款0A流程号']),values:{...r.values,'申请日期':empty()}}));
 const negotiatedObjects=negotiated.records.map(r=>{
  const target={record:r,normal:false,sourceOA:clone(r.values['对公付款0A流程号']),values:{...r.values}},key=classification(r).key;
  const candidates=key?ledger.filter(l=>classification(l).key===key&&[...SUPPLEMENT_HEADERS,'OA合同编号'].every(h=>compatible(r,l,h))):[];
  if(candidates.length===1)for(const h of SUPPLEMENT_HEADERS){
   const source=candidates[0].values[h],c=targetCols[h];
   const merged=(negotiated.sheet['!merges']||[]).some(m=>r.r>=m.s.r&&r.r<=m.e.r&&c>=m.s.c&&c<=m.e.c&&(r.r!==m.s.r||c!==m.s.c));
   if(blank(target.values[h])&&usable(source)&&!merged)set(target,h,cell(source.v));
  }
  target.record={...r,values:{...target.values}};return target;
 });
 const targets=[...negotiatedObjects,...normalObjects];
 function set(target,key,c){if(!target.normal&&targetCols[key]===undefined)return;target.values[key]=clone(c);if(!target.normal)updateMap.set(X.utils.encode_cell({r:target.record.r,c:targetCols[key]}),clone(c));}
 // Supplier-directory terms take priority; unmatched suppliers fall back to the ledger.
 for(const target of negotiatedObjects){
  const supplier=target.values['供应商名称'],name=usable(supplier)?supplierKey(supplier.v):'',group=directoryTerms.get(name)||supplierTerms.get(name);
  if(!group)continue;
  const column=targetCols['账期'],merged=(negotiated.sheet['!merges']||[]).some(m=>m.s.r<=target.record.r&&m.e.r>=target.record.r&&m.s.c<=column&&m.e.c>=column);
  if(merged){issue('payment-terms-merge:'+target.record.id,'payment-terms','账期处于合并单元格中，不能按供应商逐行填充。请先取消原表账期合并后重新上传，或确认保留原值。',target.record);continue;}
  const selected=chooseTerms(target.record,group);if(selected)set(target,'账期',selected);
 }
 function applyFinancial(target){
  const src=target.record;
  const a=money(target.values['申请付款金额']),p=money(src.values['已付金额']);
  if(currencyConflict(src)){issue('amount:'+src.id,'amount','申请、已付或剩余金额的币种不一致，不能跨币种计算余额。请核实台账，本次保留原付款情况。',src);return;}
  if(p.blank||blank(src.values['已付金额']))return;
  if(a.cents===undefined||p.cents===undefined){issue('amount:'+target.record.id,'amount','申请金额或已付金额不是可用的分精度数值（含公式结果缺失），保留原付款情况。',target.record);return;}
  // 李奇按合同口径记录付款情况，不用本次申请金额重算余额及结清状态。
  if(src.owner==='李奇')return;
  const balance=a.cents-p.cents;
  if(balance<0n||a.cents<0n||p.cents<0n){issue('amount:'+target.record.id,'amount','金额为负或已付超过申请金额，不能自动判断结清；保留原付款情况。',target.record);return;}
  const expected=balance===0n?'是':'否',declared=settled(value(src,'是否结清'));
  const retained=settled(target.values['是否结清']?.v);
  if((declared&&declared!==expected)||(!declared&&retained&&retained!==expected)){const chosen=issue('settlement:'+target.record.id,'settlement','台账结清状态与申请金额减已付金额矛盾。',target.record,[{value:'keep',label:'保留原付款情况'},{value:'recalculate',label:'确认以明确金额重算并更新结清状态'}])[0];if(chosen!=='recalculate')return;}
  set(target,'已付金额',amountCell(p.cents,src.currency));set(target,'是否结清',cell(expected));
  const r=target.index+2;
  set(target,'剩余金额',{...amountCell(balance,src.currency),f:X.utils.encode_col(NORMAL_HEADERS.indexOf('本次申请付款金额'))+r+'-'+X.utils.encode_col(NORMAL_HEADERS.indexOf('已付金额'))+r});
 }
 normalObjects.forEach(applyFinancial);
 const applicationsByKey=new Map();
 for(const record of applications.records){const key=classification(record).key;if(key){if(!applicationsByKey.has(key))applicationsByKey.set(key,[]);applicationsByKey.get(key).push(record);}}
 function normalApplications(target){
  const key=classification(target.record).key,ids=oas(target.record),matched=[],ambiguous=[];
  const peers=normalObjects.filter(t=>classification(t.record).key===key);
  for(const r of (applicationsByKey.get(key)||[]).filter(r=>eligibleApplication(r,true))){
   const reference=r.values[applicationOAField],targetReference=target.values['对公付款0A流程号'];
   if([reference,targetReference].some(c=>c?.t==='e'||(c?.f&&(c.v==null||c.v===''))))continue;
   const applicationCodes=applicationIds(r);
   if(ids.length&&applicationCodes.length){
    if(applicationCodes.every(id=>ids.includes(id)))matched.push(r);
   }else if(peers.length===1)matched.push(r);
   else ambiguous.push(r);
  }
  return {matched,ambiguous,peers};
 }
 function matchingApplications(target,preferOA=false){
  if(target.normal)return normalApplications(target).matched;
  if(preferOA){
   const ids=oas(target.record),matched=applications.records.filter(r=>eligibleApplication(r,target.normal)&&sameCurrency(r,target.record)&&applicationIds(r).some(id=>ids.includes(id)));
   if(matched.length)return matched;
  }
  return (applicationsByKey.get(classification(target.record).key)||[]).filter(r=>eligibleApplication(r,target.normal));
 }
 function reviewApplication(target,message,sources,highlightReview=false){
  if(!sources.some(r=>!isReapplication(r)))return;
  if(!target.normal&&!highlightReview&&isApplicationNegotiated(target.record))return;
  const source=target.record.source,amount=money(target.values['申请付款金额']);
  const display=c=>c?.t==='e'?c.w||'Excel错误':c?.f&&(c.v==null||c.v==='')?'公式结果不可用':c?.v??'';
  const status=highlightReview?str(target.values['是否提交付款申请单']?.v):matchingApplications(target,true).length?'已提交':'未申请';
  (highlightReview?highlightReviews:reviewRows).push([cell(target.normal?'正常付款':'谈判付款'),cell(display(target.values['供应商名称'])),cell(display(target.values['付款主体'])),amount.cents!==undefined?amountCell(amount.cents,target.record.currency):cell(display(target.values['申请付款金额'])),cell(status),cell(message),cell(source.file),cell(source.sheet),cell(source.row),cell(reviewOwner(target))]);
 }
 function applyApplications(target){
  const {matched,ambiguous,peers}=normalApplications(target);
  if(matched.length)highlightedNormal.add(target.index+2);
  set(target,'是否提交付款申请单',cell(matched.length?'已提交':'未申请'));
  set(target,'提交时间汇总',submissionSummary(matched));
  set(target,'申请日期',applicationDateCell(matched));
  const reviewable=ambiguous.filter(r=>!isReapplication(r));
  if(reviewable.length)reviewApplication(target,'付款申请归属核对：同一供应商、同一申请金额对应多笔正常付款，缺少有效 OA 号，无法区分。\n当前付款 OA 号：'+(str(target.values['对公付款0A流程号']?.v)||'空白')+'。\n候选付款 OA 号：'+[...new Set(peers.map(t=>str(t.values['对公付款0A流程号']?.v)||'空白'))].join('、')+'。\n申请来源：'+reviewable.map(r=>r.source.file+' / '+r.source.sheet+' 第 '+r.source.row+' 行').join('；')+'。\n需要处理：核实并补充付款申请汇总的流程编码及台账的对公付款0A流程号，再重新上传；本次未将这些申请计入提交状态或标红。',reviewable);
 }
 function checkApplicationDates(target,matched){
  const invalid=matched.filter(a=>{const d=date(a.values['申请日期'],a.date1904);return d.invalid||d.v==='';});
  if(invalid.length)reviewApplication(target,'申请日期为空/异常，请核对。',invalid);
 }
 const notePrefixes=['批次（付款节奏跟进）：','申请日期（付款节奏跟进）：','OA备注时间（付款节奏跟进）：','付款时间（付款节奏跟进）：'];
 const selectedPlanColumns=FundsTotalValidation.selectColumns(negotiated),planDateColumns=[...selectedPlanColumns.dateColumns];
 const isPlanHeader=c=>{
  const header=negotiated.sheet[X.utils.encode_cell({r:negotiated.headerRow,c})];
  return header?.t!=='e'&&typeof header?.v==='string'&&/^(?:\d{4}[年./-]\d{1,2}(?:[月./-]\d{1,2}日?)?|\d{1,2}月\d{1,2}日?)$/.test(str(header.v));
 };
 // Keep malformed date candidates visible for review, but never count them as valid installments.
 for(let c=0;c<=negotiated.range.e.c;c++)if(!planDateColumns.includes(c)&&isPlanHeader(c))planDateColumns.push(c);
 planDateColumns.sort((a,b)=>a-b);
 const monthlyHeaders=negotiated.headers.flatMap((h,c)=>{const m=norm(h).match(/^(\d{4})年(\d{1,2})月(?:支付|付款)$/);return m?[{year:+m[1],month:+m[2],c}]:[];}),planDates=new Map(),batchYearAdjustments=[];
 for(const c of planDateColumns){
  const address=X.utils.encode_cell({r:negotiated.headerRow,c}),header=negotiated.sheet[address];let parsed=date(header,negotiated.date1904);
  if(!parsed.invalid&&parsed.v!==''){
   const parts=X.SSF.parse_date_code(parsed.v),years=[...new Set(monthlyHeaders.filter(h=>h.month===parts.m).map(h=>h.year))];
   if(years.length===1&&years[0]!==parts.y){
    const year=years[0],answer=issue('batch-year:'+negotiated.sheetName+'!'+address,'batch-year','计划表头 '+address+' 为 '+X.SSF.format(DATE_FORMAT,parsed.v)+'，同月支付汇总表头为 '+year+'年'+parts.m+'月。请确认批次排序年份；原表头保持不变。',headerRecord(negotiated),[{value:'keep',label:'按原表头 '+parts.y+' 年计算'},{value:'year:'+year,label:'确认按 '+year+' 年计算，保留原表头'}])[0];
    if(answer==='year:'+year){parsed=date(cell(year+'-'+parts.m+'-'+parts.d));batchYearAdjustments.push({address,originalYear:parts.y,year,date:X.SSF.format('yyyy-mm-dd',parsed.v)});}
   }
  }
  planDates.set(c,parsed);
 }
 const headerBands=FundsTotalValidation.paymentHeaderBands(negotiated);
 const batchPlansByRow=new Map(),batchPlans=[],manualBatchCells=new Set();
 const merges=negotiated.sheet['!merges']||[],mergedAt=(r,c)=>merges.find(m=>r>=m.s.r&&r<=m.e.r&&c>=m.s.c&&c<=m.e.c&&(m.s.r!==m.e.r||m.s.c!==m.e.c));
 for(const target of negotiatedObjects){
  const batches=[];
  for(const c of planDateColumns){
   const address=X.utils.encode_cell({r:target.record.r,c}),source=negotiated.sheet[address],amount=money(source,target.record.currency),parsed=planDates.get(c),header=negotiated.sheet[X.utils.encode_cell({r:negotiated.headerRow,c})];
   if(amount.blank||amount.cents===0n)continue;
   const valid=!parsed.invalid&&parsed.v!=='',merged=!!mergedAt(target.record.r,c)||!!mergedAt(negotiated.headerRow,c),label=valid?X.SSF.format(DATE_FORMAT,parsed.v):str(header?.w??header?.v);
   batches.push({address,c,amount:amount.cents,valid,date:parsed.v,merged,label:label+'（'+address+'，'+(amount.cents===undefined?'金额异常':centsText(amount.cents,target.record.currency))+(merged?'，合并单元格':'')+'）'});
  }
  const counted=batches.filter(b=>b.valid&&b.amount!==undefined&&!b.merged).sort((a,b)=>a.date-b.date||a.c-b.c);
  counted.forEach((b,i)=>{b.ordinal=i+1;b.count=counted.length;});batchPlansByRow.set(target.record.r,batches);
  batchPlans.push({row:target.record.r+1,count:counted.length,kind:counted.length>=2?'分批':counted.length===1?'单笔':'待核对',cells:counted.map(b=>({address:b.address,ordinal:b.ordinal,date:X.SSF.format('yyyy-mm-dd',b.date)}))});
  for(const b of counted)if(negotiated.sheet[b.address]?.c?.length){
   if(batchCommentPayment(negotiated.sheet[b.address],b.amount).manualConfirmed){manualBatchCells.add(b.address);continue;}
   const lines=negotiated.sheet[b.address].c.flatMap(c=>str(c.t).split(/\r\n?|\n/));
   batchComments[b.address]=notePrefixes.map((prefix,i)=>i===0?prefix+'共'+b.count+'批，第'+b.ordinal+'批':lines.find(line=>line.startsWith(prefix))||(i===1?lines.find(line=>line.startsWith('申请日期（资金整理）：'))?.replace('申请日期（资金整理）：',prefix):null)||prefix+'未记录');
  }
 }
 const applicationBatchNumber=r=>applicationBatch(['核对说明','备注'].map(h=>str(r.values[h]?.v)).join('\n'));
 const originalBatchMatches=new Map(),relocatedBatchMatches=new Map(),pendingDateMatches=[],confirmedDates=new Map();
 for(const r of applications.records){
  if(!eligibleApplication(r,false))continue;
  const amount=money(r.values['申请付款金额']).cents,ids=applicationIds(r),dates=submissionDates(r.values['申请日期'],r.date1904)||[],candidates=[],pending=[];
  if(amount===undefined||amount<=0n||!dates.length)continue;
  for(const target of negotiatedObjects){
   if(!sameCurrency(r,target.record)||classification(r).name!==classification(target.record).name||!compatible(r,target.record,'付款主体')||ids.length&&!ids.some(id=>oas(target.record).includes(id)))continue;
   const batches=batchPlansByRow.get(target.record.r)||[];
   for(const b of batches){
    if(b.amount!==amount||!b.valid||b.merged)continue;
    const note=batchCommentPayment(negotiated.sheet[b.address],amount);
    if(note.applicationDates.some(d=>dates.includes(d)))candidates.push(b.address);
    else if(note.pendingDates.some(d=>dates.includes(d)))pending.push({b,batches,note});
   }
  }
  if(candidates.length===1){
   originalBatchMatches.set(r,candidates[0]);
   if(ids.length===1&&dates.length===1&&!isReapplication(r))confirmedDates.set(candidates[0],{oa:ids[0],date:dates[0]});
  }
  if(!candidates.length&&pending.length===1&&dates.length===1&&ids.length===1&&!isReapplication(r)){
   const {b,batches,note}=pending[0];
   if(!note.conflict&&!note.applicationDates.length&&note.pendingDates.length===1)pendingDateMatches.push({r,b,batches,oa:ids[0],date:dates[0]});
  }
 }
 // 单独一条按顺序推测的日期不能在重传时自证。用同一 OA 已独立匹配的另一笔同额申请区分批次。
 for(const {r,b,batches,oa,date} of pendingDateMatches){
  const distinct=batches.some(other=>{
   const confirmed=confirmedDates.get(other.address);
   return other!==b&&other.amount===b.amount&&confirmed?.oa===oa&&confirmed.date!==date;
  });
  if(distinct)originalBatchMatches.set(r,b.address);
 }
 function submissionKey(r){
  const relocated=relocatedBatchMatches.get(r),ids=applicationIds(r),info=classification(r),negotiatedApplication=eligibleApplication(r,false)&&(applicationTypes.has(r)||negotiatedObjects.some(t=>classification(t.record).name===info.name&&(info.key===classification(t.record).key||ids.some(id=>oas(t.record).includes(id))))),batch=negotiatedApplication?applicationBatchNumber(r):'',original=relocated?.batch.address||originalBatchMatches.get(r);return (ids.length||batch||original)&&info.key?JSON.stringify([applicationTypes.get(r)||'',[...new Set(ids)].sort(),info.key,batch||original||'']):null;
 }
 function uniqueSubmissions(matched){
  const seen=new Set();return matched.filter(r=>{const key=submissionKey(r);if(!key)return true;if(seen.has(key))return false;seen.add(key);return true;});
 }
 function highlightBatches(target,matched,ambiguous=[]){
  if(!matched.length&&!ambiguous.length)return;
  const batches=batchPlansByRow.get(target.record.r)||[];
  const sourceLabel=r=>r.source.file+' / '+r.source.sheet+' 第 '+r.source.row+' 行';
  const actions={
   '申请金额为空、异常或非正数':'核实申请表“本次申请付款金额”，修正空值、异常金额或公式结果后重新上传',
   '未找到金额相等的分批':'核实申请表“本次申请付款金额”；若填错，修改申请表；若金额正确，核实谈判表该行是否漏列或错列分批日期和金额，有误再修正并重新上传',
   '同额分批已全部对应其他申请':'核对本次对应的付款批次、流程编码和原申请日期批注；相同金额不代表重复申请，不要覆盖已对应其他申请的批次',
   '分批日期无法识别，不能按日期排序':'将谈判表候选日期表头核实为完整年月日，再重新上传',
   '分批金额或日期表头位于合并单元格，归属不清':'人工确认该合并金额或日期对应的付款批次；本工具保留合并结构，请确认后在导出表标记对应金额',
   '最早日期存在多个同额批次，归属不清':'核实同日同额批次是否重复；若为独立批次，请确认本次对应哪一批，并在导出表标记该金额',
   '付款申请归属不明':'核对申请表与谈判表的流程编码、供应商及金额，确认本次申请对应哪笔付款，修正归属信息后重新上传',
   '同额批次缺少唯一付款归属':'补充正确的第几批，或核实对应金额格的原申请日期批注；本次仅标黄，不分配付款时间或标红',
   '明确批号与原申请日期批注冲突':'核实申请批号及原批注申请日期，使其唯一对应同一金额格'
  };
  function reviewCandidates(application,reason,exact){
   const info=classification(application),subject=entity(value(application,'付款主体'));
   const alternatives=['未找到金额相等的分批','同额分批已全部对应其他申请'].includes(reason)&&info.name&&subject?negotiatedObjects.filter(t=>t!==target&&sameCurrency(application,t.record)&&classification(t.record).name===info.name&&entity(value(t.record,'付款主体'))===subject).flatMap(t=>(batchPlansByRow.get(t.record.r)||[]).filter(b=>b.valid&&!b.merged&&b.amount===info.cents).map(b=>({target:t,batch:b}))):[];
   if(alternatives.length){
    const oldNotes=exact.flatMap(b=>(negotiated.sheet[b.address]?.c||[]).map(c=>b.address+'：'+str(c.t))).join('；');
    reviewApplication(target,'申请批次及OA号核对：申请金额 '+amountText(application.values['申请付款金额'],application.currency)+'；申请流程编码 '+(str(value(application,applicationOAField))||'空白')+'。申请来源：'+sourceLabel(application)+'。'+
     '该编号对应原谈判记录 '+sourceLabel(target.record)+'，申请总金额 '+amountText(target.values['申请付款金额'],target.record.currency)+'。'+(oldNotes?'原批注：'+oldNotes+'。':'')+
     '其他同供应商、同付款主体、同分批金额记录：'+alternatives.map(({target:t,batch:b})=>sourceLabel(t.record)+'，OA号 '+(str(value(t.record,'对公付款0A流程号'))||'空白')+'，'+b.label).join('；')+'。'+
     '需要处理：核对申请表该行流程编码及实际付款批次；确认后修正申请表并重新上传。候选金额已存在，但归属尚未唯一确认，本次保留原编号、批注和底色。',[application],true);
    return;
   }
   // Keep every candidate while staying below Excel's maximum row height.
   for(let start=0;start<Math.max(1,exact.length);start+=10){
    const end=Math.min(start+10,exact.length),label=exact.length>10?'候选日期（'+(start+1)+'-'+end+'/'+exact.length+'）':'候选日期';
    const candidates=exact.slice(start,end).map(b=>b.label).join('、')||'无金额相等的批次';
    const location=exact.length?'':'谈判位置：'+sourceLabel(target.record)+'，本行申请付款金额 '+amountText(target.values['申请付款金额'],target.record.currency)+'。';
    reviewApplication(target,'申请标红核对：申请金额 '+amountText(application.values['申请付款金额'],application.currency)+'；'+reason+'，本笔未标红。'+label+'：'+candidates+'。申请来源：'+sourceLabel(application)+'。'+location+'需要处理：'+actions[reason]+'。',[application],true);
   }
  }
  for(const application of uniqueSubmissions(matched)){
   const amount=money(application.values['申请付款金额']).cents,exact=amount!==undefined&&amount>0n?batches.filter(b=>b.amount===amount):[];
   const key=submissionKey(application),group=key?matched.filter(r=>submissionKey(r)===key):[application],batch=applicationBatchNumber(application);
   const requestedDates=new Set(group.flatMap(r=>submissionDates(r.values['申请日期'],r.date1904)||[]));
   const dated=exact.filter(b=>group.some(r=>originalBatchMatches.get(r)===b.address)||batchCommentPayment(negotiated.sheet[b.address],amount).applicationDates.some(d=>requestedDates.has(d))),numbered=batch?exact.filter(b=>b.ordinal===Number(batch)):[];
   const evidenceConflict=!!batch&&(numbered.length!==1||dated.length>0&&!dated.includes(numbered[0]));
   const relocated=relocatedBatchMatches.get(application)?.batch;
   const identified=!evidenceConflict?(relocated|| (batch?numbered[0]:dated.length===1?dated[0]:exact.length===1?exact[0]:null)):null;
   const remaining=exact.filter(b=>!highlightedNegotiated.has(b.address)).sort((a,b)=>a.date-b.date||a.c-b.c),first=identified&&!highlightedNegotiated.has(identified.address)?identified:remaining[0];
   const identityCompatible=group.every(r=>classification(r).name===classification(target.record).name&&compatible(r,target.record,'付款主体'));
   const unique=!!identified&&first===identified&&!ambiguous.length&&identityCompatible;
   if(first&&remaining.every(b=>b.valid)&&!first.merged&&(unique||remaining.length===1||first.date<remaining[1].date)){
    highlightedNegotiated.add(first.address);
    for(const r of group)applicationBatchMatches[r.id]={address:first.address,unique};
    // A dated manual payment note keeps the user's comment and fill; it is not a payment-status source.
    const manual=manualBatchCells.has(first.address);
    const dates=applicationDateCell(group);
    if(!manual)applicationComments[first.address]='申请日期（付款节奏跟进）：'+(dates.t==='n'?X.SSF.format(DATE_FORMAT,dates.v):dates.v)+(unique?'':'（批次归属待核对）');
    const lines=batchComments[first.address]||notePrefixes.map((prefix,i)=>prefix+(i===0?'共'+first.count+'批，第'+first.ordinal+'批':'未记录'));
    lines[1]=applicationComments[first.address];
    if(unique){
     const current=group.filter(r=>!isReapplication(r)),events=header=>current.map(r=>applicationEvent(r,header)),paid=events('是否已付款');
     for(const [index,header]of [[2,'是否OA备注'],[3,'是否已付款']]){
      const entries=events(header),known=entries.filter(e=>e.state!=='unknown').sort((a,b)=>String(a.sort||'').localeCompare(String(b.sort||'')));
      lines[index]=notePrefixes[index]+([...new Set(known.map(e=>e.text))].join('；')||'未记录');
     }
     const done=paid.some(e=>e.state==='done'),conflict=paid.some(e=>e.state==='no'||e.state==='invalid');
     if(done&&!conflict)highlightedPaid.add(first.address);
     if(done&&conflict)reviewApplication(target,'付款批次核对：同批申请的“是否已付款”存在相反或异常内容，保留来源信息，本次不标红。申请来源：'+current.map(sourceLabel).join('；')+'。',current,true);
     const original=batchCommentPayment(negotiated.sheet[first.address],amount);
     if(done&&original.conflict)reviewApplication(target,'付款批次核对：申请汇总确认已付款，但 '+first.address+' 的原人工批注包含未付、退款或部分付款信息，请核实；付款进度仍按本条申请汇总显示。',current,true);
    }else if(manual||group.some(r=>applicationEvent(r,'是否已付款').state==='done')||evidenceConflict){reviewCandidates(application,!identityCompatible?'付款申请归属不明':evidenceConflict?'明确批号与原申请日期批注冲突':'同额批次缺少唯一付款归属',exact);}
    if(!manual)batchComments[first.address]=lines;
    continue;
   }
   const reason=amount===undefined||amount<=0n?'申请金额为空、异常或非正数':!exact.length?'未找到金额相等的分批':!remaining.length?'同额分批已全部对应其他申请':remaining.some(b=>!b.valid)?'分批日期无法识别，不能按日期排序':first.merged?'分批金额或日期表头位于合并单元格，归属不清':'最早日期存在多个同额批次，归属不清';
   const reviewSource=key?matched.find(r=>submissionKey(r)===key&&!isReapplication(r)):application;
   if(reviewSource)reviewCandidates(reviewSource,reason,exact);
  }
  for(const application of uniqueSubmissions(ambiguous.filter(r=>!isReapplication(r)))){
   const amount=money(application.values['申请付款金额']).cents,exact=amount!==undefined&&amount>0n?batches.filter(b=>b.amount===amount):[];
   reviewCandidates(application,'付款申请归属不明',exact);
  }
 }
 const flowCurrencyMatches=(record,flowRow)=>sameCurrency(record,flowRow)||!flowRow.currency&&oas(record).includes(flowId(flowRow));
 const flowProblems=r=>OA_FIELDS.filter(f=>{const c=r.values[f];return c?.t==='e'||(c?.f&&(c.v==null||c.v===''));});
 const flowText=(r,f)=>{const c=r.values[f];return f==='付款金额'&&usd(r)?amountText(c,r.currency):c?.t==='e'?c.w||'Excel错误':c?.f&&(c.v==null||c.v==='')?'公式结果不可用':str(c?.v);};
 const flowLabel=r=>`${r.source.file} / ${r.source.sheet} 第 ${r.source.row} 行；流程编号 ${flowText(r,'流程编号')}；收款单位 ${flowText(r,'收款单位')}；付款金额 ${flowText(r,'付款金额')}；`+FLOW_FIELDS.map(f=>f+'='+flowText(r,f)).join('；');
 const flows=new Map();for(const r of flow.records){const id=flowId(r);if(!flows.has(id))flows.set(id,[]);flows.get(id).push(r);}
 // OA exports repeat the process total on invoice detail rows; never sum these amounts.
 for(const [id,rows] of flows)flows.set(id,[...new Map(rows.map(r=>{
  const amount=money(r.values['付款金额']);
  return [JSON.stringify([payee(r),usd(r),amount.cents?.toString()??['invalid',r.values['付款金额']],...FLOW_FIELDS.map(f=>str(value(r,f))),flowProblems(r)]),r];
 })).values()]);
 const flowRecords=[...flows.values()].flat();let oaConsistent=0,oaMatched=0;
 const oaReviews=[],paidReviews=[],supplierConflicts=new Set(),paidOAConflicts=new Set();
 function identityEvidence(records){
  const groups=new Map();
  for(const r of records){
   const key=JSON.stringify([flowId(r),payee(r),flowText(r,'付款金额')]);
   if(!groups.has(key))groups.set(key,[]);groups.get(key).push(r);
  }
  return [...groups.values()].map(rows=>{
   const first=rows[0],sources=[...new Set(rows.map(r=>r.source.file+'/'+r.source.sheet+'!'+r.source.row))];
   return '流程 '+flowId(first)+'｜收款单位：'+flowText(first,'收款单位')+'｜付款金额：'+flowText(first,'付款金额')+'｜来源：'+sources.join('、');
  }).join('\n');
 }
 for(const target of targets){
  if(target.normal&&target.missingOA)continue;
  if(!target.normal&&explicitNonpayment(target.sourceOA))continue;
  const info=classification(target.record);
  const originalIds=[...new Set([target.sourceOA,target.values['对公付款0A流程号']].flatMap(c=>c?.t==='e'?[]:codes(c?.v)))];
  const originalFlows=flow.records.filter(r=>originalIds.includes(flowId(r))&&r.values['流程编号']?.t!=='e');
  const matches=info.key?flow.records.filter(r=>flowCurrencyMatches(target.record,r)&&payee(r)===info.name&&money(r.values['付款金额']).cents===info.cents):[];
  // An existing OA belonging to another supplier is a conflict, not authority for automatic replacement.
  if(originalFlows.some(r=>r.currency&&!sameCurrency(target.record,r))){
   supplierConflicts.add(target);
   oaReviews.push({target,message:'OA付款币种冲突：原流程与申请付款金额的美元标识不一致，保留原编号，未自动匹配或同步付款。请核对来源币种。',evidence:identityEvidence(originalFlows)});
   continue;
  }
  if(info.name&&originalFlows.some(r=>payee(r)&&payee(r)!==info.name)){
   supplierConflicts.add(target);
   set(target,'对公付款0A流程号',target.sourceOA);
   target.record={...target.record,values:{...target.record.values,'对公付款0A流程号':clone(target.sourceOA)}};
   const old=str(target.values['对公付款0A流程号']?.v)||'空白';
   const message='OA供应商冲突：原对公付款0A流程号“'+old+'”，保留原编号、流程信息及付款申请信息，未自动更新。\n'
    +'本行供应商：'+str(value(target.record,'供应商名称'))+'｜申请付款金额：'+amountText(target.values['申请付款金额'],target.record.currency)+'\n'
    +'原编号在OA表中的记录：\n'+identityEvidence(originalFlows)
    +(matches.length?'\n按本行供应商＋金额找到的候选：\n'+identityEvidence(matches):'\n未找到本行供应商＋金额完全一致的候选。')
    +'\n需要核对：'+(target.normal?'正常付款':'谈判付款')+'sheet的供应商、申请付款金额和对公付款OA号，确认后修改来源文件并重新上传。';
   oaReviews.push({target,message});continue;
  }
  if(!info.key)continue;
  if(!matches.length){
   const linked=[];
   for(const record of ledger.filter(r=>classification(r).key===info.key)){
    const ids=oas(record),verified=flow.records.filter(r=>ids.includes(flowId(r))&&flowCurrencyMatches(record,r)&&money(r.values['付款金额']).cents===info.cents&&payee(r)&&payee(r)!==info.name&&r.values['流程编号']?.t!=='e');
    if(verified.length)linked.push({record,verified});
   }
   if(linked.length&&!linked.some(p=>p.verified.some(r=>oas(target.record).includes(flowId(r))))){
    const old=str(target.values['对公付款0A流程号']?.v)||'空白';
    const details=linked.map(p=>'台账供应商“'+str(value(p.record,'供应商名称'))+'”；申请付款金额 '+centsText(info.cents,target.record.currency)+'；台账来源 '+p.record.source.file+'/'+p.record.source.sheet+'!'+p.record.source.row+'\n'+[...new Set(p.verified.map(r=>'查到的流程编码：'+flowId(r)+'；OA收款单位“'+flowText(r,'收款单位')+'”；OA付款金额 '+centsText(info.cents,target.record.currency)+'；流程来源：'+r.source.file+' / '+r.source.sheet+' / 第'+r.source.row+'行'))].join('\n')).join('\n');
    oaReviews.push({target,message:'OA名称差异待核对\n当前对公付款OA号：'+old+'\n查到的流程编码：'+[...new Set(linked.flatMap(p=>p.verified.map(flowId)))].join('、')+'\n请核对是否需要更新当前OA号。供应商名称＋申请付款金额与资金台账一致，台账OA号及金额与对公付款一致，但OA收款单位名称不同。仅核对，不自动更新OA号。\n'+details,evidence:[...new Set(linked.flatMap(p=>p.verified.map(r=>r.source.file+'/'+r.source.sheet+'!'+r.source.row)))].join('；')});
   }
   // A scheduled instalment is evidence for review, never authority to replace the payment OA.
   if(!target.normal&&info.cents>0n){
    const plans=[];
    for(const t of ledgerTables)for(const record of t.records){
     const total=classification(record),ids=oas(record);
     if(!sameCurrency(record,target.record)||total.name!==info.name||total.cents===undefined||total.cents<=info.cents||!ids.length)continue;
     const verified=flow.records.filter(r=>ids.includes(flowId(r))&&flowCurrencyMatches(record,r)&&payee(r)===info.name&&money(r.values['付款金额']).cents===total.cents&&r.values['流程编号']?.t!=='e');
     if(!verified.length)continue;
     const dates=[];
     for(let c=0;c<=t.range.e.c;c++){
      const header=t.sheet[X.utils.encode_cell({r:t.headerRow,c})],d=date(header,t.date1904),address=X.utils.encode_cell({r:record.r,c});
      if(header?.t==='e'||d.invalid||d.v===''||money(t.sheet[address]).cents!==info.cents)continue;
      dates.push(X.SSF.format('yyyy-mm-dd',d.v)+'（'+address+'）');
     }
     if(dates.length)plans.push({record,total:total.cents,dates,verified});
    }
    if(plans.length&&!plans.some(p=>p.verified.some(r=>oas(target.record).includes(flowId(r))))){
     const original=str(target.values['对公付款0A流程号']?.v)||'空白';
     const details=plans.map(p=>'流程 '+[...new Set(p.verified.map(flowId))].join('、')+'；申请总金额 '+centsText(p.total,p.record.currency)+'；计划日期 '+p.dates.join('、')+'；台账来源 '+p.record.source.file+'/'+p.record.source.sheet+'!'+p.record.source.row).join('\n');
     oaReviews.push({target,message:'分批付款OA待核对：原对公付款0A流程号“'+original+'”；谈判金额 '+centsText(info.cents,target.record.currency)+' 匹配资金台账付款日期列金额，但与申请总金额不同。仅核对，不自动补齐。\n'+details,evidence:[...new Set(plans.flatMap(p=>p.verified.map(r=>r.source.file+'/'+r.source.sheet+'!'+r.source.row)))].join('；')});
    }
   }
   continue;
  }
  const ids=[...new Set(matches.map(flowId))],oldIds=target.sourceOA.t==='e'?[]:codes(target.sourceOA.v);
  if(oldIds.length&&oldIds.every(id=>ids.includes(id)))continue;
  const old=target.sourceOA.t==='e'?target.sourceOA.w||'Excel错误':target.sourceOA.f&&(target.sourceOA.v==null||target.sourceOA.v==='')?'公式结果不可用':str(target.sourceOA.v)||'空白';
  const identityProblem=r=>flowProblems(r).some(f=>['流程编号','收款单位','付款金额'].includes(f))||codes(flowId(r)).length!==1||codes(flowId(r))[0]!==flowId(r);
  const conflicting=ids.flatMap(id=>flows.get(id)||[]).some(r=>identityProblem(r)||!flowCurrencyMatches(target.record,r)||payee(r)!==info.name||money(r.values['付款金额']).cents!==info.cents);
  const col=targetCols['对公付款0A流程号'],row=target.record.r;
  const merged=!target.normal&&(negotiated.sheet['!merges']||[]).some(m=>row>=m.s.r&&row<=m.e.r&&col>=m.s.c&&col<=m.e.c&&(m.s.r!==m.e.r||m.s.c!==m.e.c));
  const repeatedTarget=targets.filter(t=>t.normal===target.normal&&classification(t.record).key===info.key).length>1;
  let message='OA号复核：原对公付款0A流程号“'+old+'”；';
  if(ids.length===1&&!conflicting&&!merged&&!repeatedTarget){
   set(target,'对公付款0A流程号',cell(ids[0]));
   target.record={...target.record,values:{...target.values}};
   message+='按收款单位＋付款金额唯一匹配，已更新为“'+ids[0]+'”。';
  }else{paidOAConflicts.add(target);message+=(merged?'OA号位于合并单元格':repeatedTarget?'同一供应商和金额对应多笔付款':conflicting?'OA来源编号或匹配信息异常、不一致':'匹配到多个流程编号')+'，保留当前 OA 值“'+(str(target.values['对公付款0A流程号']?.v)||'空白')+'”，请核对。';}
  const evidence=conflicting?flow.records.filter(r=>ids.includes(flowId(r))):matches;
  // Keep ambiguous OA values and financial guards; this placeholder-only notice is not actionable.
  if(repeatedTarget&&!merged&&!conflicting&&norm(old).toUpperCase()==='未提交OA'&&norm(target.values['对公付款0A流程号']?.v).toUpperCase()==='未提交OA')continue;
  oaReviews.push({target,message,evidence:evidence.map(r=>r.source.file+'/'+r.source.sheet+'!'+r.source.row).join('；')});
 }
 // Check identifier coverage independently of supplier/amount matching and application status.
 for(const target of targets){
  const original=target.sourceOA,current=target.values['对公付款0A流程号'];
  const ids=[...new Set([original,current].flatMap(c=>c?.t==='e'?[]:codes(c?.v)))];
  const missing=ids.filter(id=>!flow.records.some(r=>r.values['流程编号']?.t!=='e'&&flowId(r)===id));
  if(!missing.length)continue;
  const message='OA流程表未找到：'+missing.join('、')+'。\n核对范围：'+flow.name+' / '+flow.sheetName+'（流程编号列）。请核实OA编号或重新导出完整的OA流程表；\n需要核对：'+(target.normal?'正常付款':'谈判付款')+'sheet的对公付款OA号是否正确';
  const existing=oaReviews.find(r=>r.target===target);
  if(existing)existing.message+='\n'+message;
  else oaReviews.push({target,message});
 }
 function applyFlow(target){
  if(supplierConflicts.has(target)||target.normal&&(target.missingOA||norm(target.values['对公付款0A流程号']?.v).toUpperCase()==='未提交OA'))return;
  const ids=oas(target.record),supplier=supplierKey(value(target.record,'供应商名称')),amount=money(target.record.values['申请付款金额']);
  const valid=supplier&&target.record.values['供应商名称']?.t!=='e'&&amount.cents!==undefined&&amount.cents>=0n;
  const problems=target.normal?flowProblems:r=>flowProblems(r).filter(f=>f==='流程编号'||FLOW_FIELDS.includes(f));
  let exact=target.normal?(valid?flowRecords.filter(r=>flowCurrencyMatches(target.record,r)&&payee(r)===supplier&&money(r.values['付款金额']).cents===amount.cents):[]):
   [...new Map(ids.flatMap(id=>flows.get(id)||[]).map(r=>[JSON.stringify([flowId(r),...FLOW_FIELDS.map(f=>str(value(r,f))),problems(r)]),r])).values()];
  if(target.normal){const identified=exact.filter(r=>ids.includes(flowId(r)));if(identified.length)exact=identified;}
  if(!exact.length)return;
  const invalid=exact.filter(r=>problems(r).length);
  const conflictIds=[...new Set(exact.map(flowId))].filter(id=>(target.normal?flows.get(id):exact.filter(r=>flowId(r)===id)).length>1);
  const consistent=rows=>ids.length>0&&ids.length===rows.length&&rows.every(r=>ids.includes(flowId(r)));
  let chosen=exact;
  if(conflictIds.length||invalid.length){
   let message=invalid.length?'OA 字段含 Excel 错误或公式结果不可用，不能写入异常流程信息：'+[...new Set(invalid.flatMap(problems))].join('、')+'。':target.normal?'同一流程编号的收款单位、付款金额或进度信息存在冲突，请核对。':'同一流程编号的进度信息存在冲突，请核对。';
   message+=target.normal?' 流程信息以供应商名称与金额完全一致的 OA 记录为准。':' 谈判付款按核验后的对公付款 OA 流程号与 OA 表流程编号匹配。';
   const evidence=conflictIds.length?(target.normal?conflictIds.flatMap(id=>flows.get(id)):exact.filter(r=>conflictIds.includes(flowId(r)))):invalid;
   if(evidence.length)message+='\nOA 来源记录：\n'+evidence.map(flowLabel).join('\n');
   const answer=issue('oa:'+target.record.id,'oa',message,target.record,[{value:'keep',label:'保留原流程编号及流程信息'},...exact.filter(r=>!problems(r).length).map(r=>({value:'match:'+r.id,label:'确认匹配：'+flowLabel(r)}))],true);
   if(!answer.length||answer.includes('keep'))return;
   chosen=exact.filter(r=>answer.includes('match:'+r.id)||(!conflictIds.includes(flowId(r))&&!problems(r).length));
   const chosenIds=new Set(chosen.map(flowId));
   if(chosenIds.size!==chosen.length||exact.some(r=>!chosenIds.has(flowId(r)))){const current=issues[issues.length-1];current.resolved=false;current.message+=' 每个有冲突或异常的流程编号需要选择一个有效版本，其余无冲突流程自动保留。';return;}
  }
  oaMatched++;if(consistent(chosen))oaConsistent++;
  set(target,'流程编号',cell(chosen.map(r=>str(value(r,'流程编号'))).join('\n')));
  for(const f of FLOW_FIELDS){if(flow.map[f]===undefined)continue;set(target,f,cell(chosen.map(r=>(chosen.length>1?flowId(r)+'：':'')+str(value(r,f))).join('\n')));}
 }
 targets.forEach(applyFlow);
 // Financial updates use the final verified OA, independently of application submission amounts.
 const financialFields=['已付金额','剩余金额','是否结清'];
 const scheduleColumns=new Set([...planDateColumns,...negotiated.headers.flatMap((h,c)=>h==='付款计划'?[c]:[])]);
 const scheduleFormulas=Object.keys(negotiated.sheet).filter(a=>/^[A-Z]+[1-9]\d*$/.test(a)&&negotiated.sheet[a].f&&scheduleColumns.has(X.utils.decode_cell(a).c));
 function referencesFinancial(address,financial,seen=new Set()){
  if(financial.has(address))return true;if(seen.has(address))return false;seen.add(address);
  const f=negotiated.sheet[address]?.f;if(!f)return false;
  const text=f.replace(/"(?:[^"]|"")*"/g,'').replace(/\$/g,'').toUpperCase(),refs=text.match(/\b[A-Z]{1,3}[1-9]\d*\b/g)||[];
  for(const match of text.matchAll(/\b([A-Z]{1,3}[1-9]\d*):([A-Z]{1,3}[1-9]\d*)\b/g)){
   const a=X.utils.decode_cell(match[1]),b=X.utils.decode_cell(match[2]);if((b.r-a.r+1)*(b.c-a.c+1)>20000)return true;
   for(let r=a.r;r<=b.r;r++)for(let c=a.c;c<=b.c;c++)refs.push(X.utils.encode_cell({r,c}));
  }
  return refs.some(a=>referencesFinancial(a,financial,seen));
 }
 const amountAudit=ledgerAmountAudit(negotiated,ledgerTables,negotiatedObjects);
 for(const target of negotiatedObjects){
  const record=target.record,info=classification(record),ids=oas(record);
  const sameOA=r=>hasPaymentOA(r)&&oas(r).length>0&&!identifiersConflict(ids,oas(r));
  if(!hasPaymentOA(record)||!ids.length)continue;
  const related=ledger.filter(r=>sameOA(r)||(info.key&&classification(r).key===info.key));
  const matches=related.filter(r=>info.key&&classification(r).key===info.key&&sameOA(r));
  const describe=r=>'OA号 '+(str(value(r,'对公付款0A流程号'))||'空白')+'｜供应商 '+(str(value(r,'供应商名称'))||'空白')+'｜付款主体 '+(str(value(r,'付款主体'))||'空白')+'｜申请付款金额 '+amountText(r.values['申请付款金额'],r.currency)+'｜已付金额 '+amountText(r.values['已付金额'],r.currency)+'｜来源 '+r.source.file+' / '+r.source.sheet+' 第 '+r.source.row+' 行';
  const review=(reason,action,rows=matches.length?matches:related)=>paidReviews.push({target,message:'已付金额同步核对：'+reason+'；保留原已付金额、剩余金额和结清状态。\n谈判记录：'+describe(record)+rows.map(r=>'\n台账记录：'+describe(r)).join('')+'\n需要处理：'+action});
  if(supplierConflicts.has(target)||paidOAConflicts.has(target)||issues.some(q=>q.id==='oa:'+record.id&&!q.resolved)){
   review('OA号尚有冲突','先核实并修正来源表的 OA 号、供应商及申请金额，再重新上传。');continue;
  }
  const flowRows=ids.flatMap(id=>flow.records.filter(r=>flowId(r)===id));
  if(flowRows.some(r=>flowProblems(r).some(f=>['流程编号','收款单位','付款金额'].includes(f)))||ids.some(id=>new Set(flowRows.filter(r=>flowId(r)===id).map(r=>JSON.stringify([payee(r),usd(r),money(r.values['付款金额']).cents?.toString()]))).size>1)){
   review('OA来源身份或金额存在冲突','核实 OA 流程表中同一编号的收款单位和付款金额后重新上传。');continue;
  }
  if(matches.length!==1){
   // A balanced supplier total removes only the installment-size mismatch, never allocates paid money.
   if(!matches.length&&ids.length===1&&amountAudit.balancedForPaid.has(supplierCurrencyKey(info.name,record))&&related.every(r=>classification(r).name===info.name&&sameCurrency(record,r))){
    if(!usable(record.values['付款主体'])||related.some(r=>!usable(r.values['付款主体'])||!compatible(record,r,'付款主体')))review('付款主体不一致或异常','供应商本金总额已一致；如需同步实付，请核实各主体的实际付款归属，本次不分配已付金额。');
    continue;
   }
   // A merged negotiated total can represent several ledger lines; suppress only the mismatch, never allocate paid amounts.
   if(!matches.length&&ids.length===1&&info.key&&info.cents>0n&&usable(record.values['付款主体'])){
    const grouped=ledger.filter(r=>oas(r).includes(ids[0]));
    const singleTarget=negotiatedObjects.filter(t=>oas(t.record).includes(ids[0])).length===1;
    const complete=grouped.length>1&&grouped.every(r=>{
     const part=classification(r),paid=money(r.values['已付金额']);
     return sameOA(r)&&sameCurrency(record,r)&&part.name===info.name&&part.cents!==undefined&&usable(r.values['付款主体'])&&entity(value(r,'付款主体'))===entity(value(record,'付款主体'))&&
      (paid.blank||paid.cents!==undefined&&paid.cents>=0n&&paid.cents<=part.cents);
    });
    if(singleTarget&&complete&&grouped.reduce((sum,r)=>sum+classification(r).cents,0n)===info.cents)continue;
   }
   if(matches.length>1)review('同一匹配键对应多条台账记录，不能相加或任选一条','核实重复台账记录，明确唯一付款记录后重新上传。');
   else if(related.length)review('未找到 OA号、供应商和申请付款金额三项完全一致的台账记录','核对双方编号、供应商及金额；分批金额与整笔总金额不同的，请核实该批实际已付金额，勿直接套用整笔已付。');
   continue;
  }
  const source=matches[0],paid=money(source.values['已付金额']);
  if(paid.blank)continue;
  if(currencyConflict(source)||currencyConflict(record)){review('申请、已付或剩余金额币种冲突','请核实币种，不跨币种同步付款金额。');continue;}
  if(!compatible(record,source,'付款主体')){review('付款主体不一致或异常','核实双方付款主体并修正来源表后重新上传。');continue;}
  if(negotiatedObjects.filter(t=>classification(t.record).key===info.key&&sameOA(t.record)).length>1){review('同一台账记录可能重复分配到多条谈判记录','核实这些谈判记录的实际付款归属，明确后修正来源表；不得重复填入整笔已付。');continue;}
  if(paid.cents===undefined||paid.cents<0n||paid.cents>info.cents){review('台账已付金额异常、为负或超过申请金额','核实台账“已付款金额”，修正异常金额或重算缺失的公式结果后重新上传。');continue;}
  if(financialFields.some(h=>targetCols[h]===undefined)){review('谈判表缺少已付金额、剩余金额或是否结清列','补齐这三列表头后重新上传。');continue;}
  const address=h=>X.utils.encode_cell({r:record.r,c:targetCols[h]});
  if(financialFields.some(h=>(negotiated.sheet['!merges']||[]).some(m=>record.r>=m.s.r&&record.r<=m.e.r&&targetCols[h]>=m.s.c&&targetCols[h]<=m.e.c&&(m.s.r!==m.e.r||m.s.c!==m.e.c)))){review('付款情况位于合并单元格，无法确定单行金额','核实合并区域对应的付款记录；本次保留合并结构和原付款情况。');continue;}
  const remaining=target.values['剩余金额'],a=address('申请付款金额'),p=address('已付金额');
  const formula=remaining?.f?.replace(new RegExp("(?:'"+negotiated.sheetName.replace(/'/g,"''").replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+"'|"+negotiated.sheetName.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+")!",'g'),'').replace(/[\s$()]/g,'').replace(/^=/,'').toUpperCase();
  if((remaining?.f&&formula!==a+'-'+p)||target.values['是否结清']?.f){review('原剩余金额或结清公式无法验证为本行申请金额减已付金额','核实本行剩余金额公式及结清规则，确认后修正来源公式并重新上传。');continue;}
  const balance=info.cents-paid.cents;
  const changes=[['已付金额',amountCell(paid.cents,record.currency)],['剩余金额',{...amountCell(balance,record.currency),f:remaining?.f||a+'-'+p}],['是否结清',cell(balance===0n?'是':'否')]].filter(([h,c])=>target.values[h]?.t!==c.t||target.values[h]?.v!==c.v);
  const financial=new Set(changes.map(([h])=>address(h))),affectedPlan=scheduleFormulas.filter(a=>referencesFinancial(a,financial));
  if(affectedPlan.length){review('付款计划公式依赖本行付款情况，自动同步会改变原分批金额','核实付款计划公式 '+affectedPlan.join('、')+'，将分批计划与实付余额区分后重新上传。');continue;}
  for(const [h,c] of changes)set(target,h,c);
 }
 normalObjects.filter(t=>!supplierConflicts.has(t)).forEach(applyApplications);
 function confirmSubmissionStatus(target,message){
  const original=str(target.values['是否提交付款申请单']?.v);
  const previous={'已全部提交':'已经提交全部','已经提交全部':'已经提交全部','已部分提交':'已经提交部分','已经提交部分':'已经提交部分','未申请':'未提交','未提交':'未提交'}[original];
  if(previous){set(target,'是否提交付款申请单',cell(previous));return;}
  const choices=['已经提交全部','已经提交部分','未提交'].map(value=>({value,label:value}));
  const answer=issue('submission-status:'+target.record.id,'submission-status',message+' 原提交状态：'+(original||'空白')+'。请确认提交进度。',target.record,choices)[0];
  set(target,'是否提交付款申请单',cell(answer||''));
 }
 const summaryInvalid=c=>c?.t==='e'||c?.f&&(c.t==='z'||c.v==null||c.v==='');
 const summaryTargets=negotiatedObjects.filter(target=>!explicitNonpayment(target.sourceOA));
 const summaryYears=new Map();
 for(let c=0;c<negotiated.headers.length;c++){
  const header=negotiated.sheet[X.utils.encode_cell({r:negotiated.headerRow,c})],parts=FundsTotalValidation.monthHeader(header)||FundsTotalValidation.headerDate(header,negotiated.date1904);
  if(parts){if(!summaryYears.has(parts.month))summaryYears.set(parts.month,new Set());summaryYears.get(parts.month).add(parts.year);}
 }
 const plannedMonths=new Map();
 const paymentsByTarget=new Map(summaryTargets.map(target=>[target,summaryPayments(target)]));
 // Resolve otherwise indistinguishable installments before de-duplicating submissions.
 // A plan column is an application date, so only use the payment month linked by the detail summary.
 function matchPaidMonths(target,matched){
  const batches=batchPlansByRow.get(target.record.r)||[];
  const groups=new Map();
  for(const r of matched){
   if(isReapplication(r)||originalBatchMatches.has(r)||relocatedBatchMatches.has(r)||applicationBatchNumber(r))continue;
   const ids=applicationIds(r),info=classification(r);
   if(ids.length!==1||!oas(target.record).includes(ids[0])||!info.key||info.cents<=0n||
      info.name!==classification(target.record).name||!compatible(r,target.record,'付款主体')||!sameCurrency(r,target.record))continue;
   const key=submissionKey(r);
   if(!groups.has(key))groups.set(key,[]);
   groups.get(key).push(r);
  }
  for(const group of groups.values()){
   const amount=classification(group[0]).cents,exact=batches.filter(b=>b.amount===amount);
   if(exact.length<2||exact.some(b=>!plannedMonths.has(b.address)))continue;
   const assignments=group.map(r=>{
    const month=applicationEvent(r,'是否已付款').month;
    // Include details without an assigned plan column when checking uniqueness.
    if(!month||paymentsByTarget.get(target)?.filter(g=>g.cents===amount&&g.stamp.slice(0,7)===month).length!==1)return null;
    const candidates=exact.filter(b=>plannedMonths.get(b.address)===month);
    if(candidates.length!==1)return null;
    const b=candidates[0],note=batchCommentPayment(negotiated.sheet[b.address],b.amount);
    if(note.applicationDates.length||note.manualConfirmed||note.conflict||note.paid)return null;
    if(matched.some(other=>originalBatchMatches.get(other)===b.address||Number(applicationBatchNumber(other))===b.ordinal))return null;
    return b.address;
   });
   if(assignments.every(Boolean))group.forEach((r,i)=>originalBatchMatches.set(r,assignments[i]));
  }
 }
 const submissions=new Map(negotiatedObjects.map(t=>[t,{rows:[],ambiguous:[],reasons:[]}]));
 const references=new Map(negotiatedObjects.map(t=>[t,oas(t.record)]));
 const batchRelocationReviews=[];
 function availableApplicationBatches(application,target){
  const info=classification(application),subject=application.values['付款主体'],other=target.record.values['付款主体'],dates=submissionDates(application.values['申请日期'],application.date1904)||[];
  if(!sameCurrency(application,target.record)||!info.name||info.cents===undefined||info.cents<=0n||!dates.length||!usable(subject)||!usable(other)||entity(subject.v)!==entity(other.v)||classification(target.record).name!==info.name||supplierConflicts.has(target)||norm(value(target.record,'对公付款0A流程号'))==='不支付')return [];
  return (batchPlansByRow.get(target.record.r)||[]).filter(b=>{
   if(!b.valid||b.merged||b.amount!==info.cents||applicationBatchNumber(application)&&b.ordinal!==Number(applicationBatchNumber(application)))return false;
   const source=negotiated.sheet[b.address],original=batchCommentPayment(source,b.amount);
   if(originalBatchMatches.get(application)===b.address)return true;
   if(original.applicationDates.length)return original.applicationDates.some(d=>dates.includes(d));
   // Existing marks reserve a batch; color alone never proves payment or authorizes overwriting it.
   const rgb=String(source?.s?.fgColor?.rgb||source?.s?.fill?.fgColor?.rgb||'').slice(-6).toUpperCase();
   const noted=(source?.c||[]).some(c=>/批次归属待核对|付款时间[（(](?:付款节奏跟进|资金整理)[）)][:：](?!未记录|未付款)/.test(str(c.t)));
   return !original.paid&&!original.conflict&&!noted&&!['FF0000','FFFF00'].includes(rgb);
  });
 }
 for(const application of applications.records.filter(r=>eligibleApplication(r,false))){
  const ids=applicationIds(application);
  let possible=negotiatedObjects.filter(t=>!supplierConflicts.has(t)&&sameCurrency(application,t.record)&&ids.some(id=>references.get(t).includes(id)));
  const applicationKey=classification(application).key;
  const byOA=possible.length>0;
  if(possible.length>1&&applicationKey){const exact=possible.filter(t=>classification(t.record).key===applicationKey);if(exact.length===1)possible=exact;}
  if(ids.length===1&&byOA&&possible.length===1&&!availableApplicationBatches(application,possible[0]).length){
   const original=possible[0],candidates=negotiatedObjects.filter(t=>t!==original).flatMap(t=>availableApplicationBatches(application,t).filter(batch=>!applications.records.some(r=>r!==application&&eligibleApplication(r,false)&&applicationIds(r).some(id=>references.get(t).includes(id))&&availableApplicationBatches(r,t).some(b=>b.address===batch.address))).map(batch=>({target:t,batch})));
   const anchored=candidates.filter(({batch})=>batchCommentPayment(negotiated.sheet[batch.address],batch.amount).applicationDates.length);
   const choices=anchored.length?anchored:candidates;
   if(choices.length){
    batchRelocationReviews.push({application,original,candidates:choices});
    if(choices.length===1){relocatedBatchMatches.set(application,choices[0]);possible=[choices[0].target];}
    else continue;
   }
  }
  if(!byOA&&applicationKey&&application.values[applicationOAField]?.t!=='e')possible=negotiatedObjects.filter(t=>!supplierConflicts.has(t)&&(!ids.length||!references.get(t).length)&&t.record.values['对公付款0A流程号']?.t!=='e'&&classification(t.record).key===applicationKey);
  if(possible.length>1){for(const t of possible){const group=submissions.get(t);group.ambiguous.push(application);group.reasons.push(byOA?'同一流程对应多笔付款，请核对归属。':'同一供应商和金额对应多笔付款，请核对归属。');}continue;}
  if(possible.length===1){
   const target=possible[0],group=submissions.get(target);
   if(ids.length>1&&(!byOA||ids.some(id=>!references.get(target).includes(id)))){group.ambiguous.push(application);group.reasons.push('申请含多个流程，请核对金额归属。');}
   else group.rows.push(application);
  }
 }
 const relocationClaims=new Map();
 for(const [application,match]of relocatedBatchMatches){const address=match.batch.address;if(!relocationClaims.has(address))relocationClaims.set(address,[]);relocationClaims.get(address).push(application);}
 for(const claims of relocationClaims.values())if(new Set(claims.map(submissionKey)).size>1)for(const application of claims){
  const group=submissions.get(relocatedBatchMatches.get(application).target);group.rows=group.rows.filter(r=>r!==application);
  relocatedBatchMatches.delete(application);batchRelocationReviews.find(r=>r.application===application).collision=true;
 }
 for(const target of negotiatedObjects){
  const group=submissions.get(target),matched=group.rows,info=classification(target.record);
  if(supplierConflicts.has(target))continue;
  if(group.ambiguous.length){
   confirmSubmissionStatus(target,[...new Set(group.reasons)].join(' '));
   reviewApplication(target,[...new Set(group.reasons)].join('\n'),group.ambiguous);highlightBatches(target,matched,group.ambiguous);continue;
  }
  if(!matched.length){
   set(target,'是否提交付款申请单',cell('未提交'));
   continue;
  }
  const originalOA=str(value(target.record,'对公付款0A流程号'));
  if(/^(?:未提交|未交|未申请)OA$/i.test(norm(originalOA)))reviewApplication(target,'已提交付款申请单，但谈判付款的对公付款0A流程号仍为“'+originalOA+'”，请核对并补充 OA 流程号。',matched);
  matchPaidMonths(target,matched);
  const uniqueMatched=uniqueSubmissions(matched),amounts=uniqueMatched.map(r=>money(r.values['申请付款金额']).cents);
  if(info.cents===undefined||amounts.some(n=>n===undefined||n<0n)){
   confirmSubmissionStatus(target,'已匹配申请，但金额为空或异常，无法计算提交进度。');
   reviewApplication(target,'申请金额为空或异常，请核对。',info.cents===undefined?matched:matched.filter(r=>{const amount=money(r.values['申请付款金额']).cents;return amount===undefined||amount<0n;}));
  }else{
   const total=amounts.reduce((a,b)=>a+b,0n);
   set(target,'是否提交付款申请单',cell(total>=info.cents?'已经提交全部':'已经提交部分'));
   if(total>info.cents)reviewApplication(target,'申请超额：累计 '+centsText(total,target.record.currency)+'，应申请 '+amountText(target.values['申请付款金额'],target.record.currency)+'。',matched);
  }
  checkApplicationDates(target,matched);
  highlightBatches(target,matched);
 }
 for(const {application,original,candidates,collision}of batchRelocationReviews){
  const matched=relocatedBatchMatches.get(application),source=application.source;
  const details=candidates.map(({target,batch})=>target.record.source.file+' / '+target.record.source.sheet+'!'+batch.address+'，OA号 '+(str(value(target.record,'对公付款0A流程号'))||'空白')+'，'+batch.label).join('；');
  reviewApplication(matched?.target||original,'申请批次OA号核对：申请金额 '+amountText(application.values['申请付款金额'],application.currency)+'；申请流程编码 '+applicationIds(application).join('、')+'。申请来源：'+source.file+' / '+source.sheet+' 第 '+source.row+' 行。'+
   (matched?'已按供应商、付款主体、金额及原批注唯一匹配到新批次：':collision?'同一候选批次对应多笔不同申请，尚未匹配：':'旧编号对应的批次金额不同或已有其他申请批注、标记；另有多个同额候选，尚未匹配：')+details+'。'+
   '需要处理：'+(matched?'核对并修正申请表该行的流程编码；本次已匹配批次，原编号保留。':'确认本次申请对应哪一批并填写正确流程编码；原批注及底色保留，不判断为重复申请。'),[application],true);
 }
 // Scan the full application source once, independently of payment targets and their review exclusions.
 const duplicateApplications=new Map();
 for(const application of applications.records){
  if(isReapplication(application))continue;
  const type=applicationTypes.get(application),ids=applicationIds(application),info=classification(application);
  if(!type||!ids.length||!info.key)continue;
  const key=submissionKey(application);
  if(!duplicateApplications.has(key))duplicateApplications.set(key,[]);
  duplicateApplications.get(key).push(application);
 }
 for(const group of duplicateApplications.values()){
  if(group.length<2)continue;
  const first=group[0],source=first.source,amount=classification(first).cents;
  const subjects=[...new Set(group.map(r=>{const c=r.values['付款主体'];return c?.t==='e'?c.w||'Excel错误':c?.f&&(c.v==null||c.v==='')?'公式结果不可用':str(c?.v);}).filter(Boolean))].join('、');
  const owners=[...new Set(group.map(r=>ledgerOwner(r,applicationIds(r))))];
  const message='重复提交：共 '+group.length+' 次，重复 '+(group.length-1)+' 次；单笔金额 '+centsText(amount,first.currency)+'；重复计入金额 '+centsText(amount*BigInt(group.length-1),first.currency)+'。';
  reviewRows.push([cell(applicationTypes.get(first)),cell(value(first,'供应商名称')),cell(subjects),amountCell(amount,first.currency),cell('已提交'),cell(message),cell(source.file),cell(source.sheet),cell(source.row),cell(owners.length===1?owners[0]:'')]);
 }
 for(const {target,message,evidence,owner,totalCents,sourceRows,subjects,entryIds} of [...oaReviews,...paidReviews,...amountAudit.reviews]){
  const source=target.record.source;
  const reviewAmount=totalCents===null?empty():totalCents!==undefined?amountCell(totalCents,target.record.currency):classification(target.record).cents===undefined?cell(target.values['申请付款金额']?.t==='e'?target.values['申请付款金额'].w||'Excel错误':target.values['申请付款金额']?.v):amountCell(classification(target.record).cents,target.record.currency);
  const submission=entryIds?[...new Set(negotiatedObjects.filter(t=>entryIds.includes(t.record.id)).map(t=>str(t.values['是否提交付款申请单']?.v)).filter(Boolean))].join('、'):target.values['是否提交付款申请单']?.v;
  reviewRows.push([cell(target.normal?'正常付款':'谈判付款'),cell(value(target.record,'供应商名称')),cell(subjects??(target.values['付款主体']?.t==='e'?target.values['付款主体'].w||'Excel错误':target.values['付款主体']?.v)),reviewAmount,cell(submission),cell(message+(evidence?'\nOA 来源：'+evidence:'')),cell(source.file),cell(source.sheet),cell(sourceRows??source.row),cell(owner??reviewOwner(target))]);
 }
 function manualPaymentDate(record){
  const id='normal-payment-date:'+record.id,requested=decisions[id];
  const raw=Array.isArray(requested)&&requested.length===1&&typeof requested[0]==='string'?requested[0]:'';
  const parsed=parsePaymentDate(raw),resolved=!!parsed;
  const supplier=record.values['供应商名称'],amount=money(record.values['申请付款金额']),month=record.values['登记月份'];
  const period=date(typeof month?.v==='string'?{...month,v:str(month.v).replace(/月$/,'')}:month,record.date1904,true);
  const historyMonth=!period.invalid&&period.t==='n'?X.SSF.format('yyyy-mm',period.v):'';
  const ledgerMonth=historyMonth?X.SSF.format(period.z,period.v):
   blank(month)?'未填写':usable(month)?str(month.w||month.v)+'（无法识别）':'无法识别';
  const missingHistoryFields=[!usable(supplier)&&'供应商',amount.cents===undefined&&'申请付款金额',!historyMonth&&'所属月份'].filter(Boolean);
  const historyKey=missingHistoryFields.length?'':JSON.stringify([norm(supplier.v),amount.cents.toString(),historyMonth,...(usd(record)?['USD']:[])]);
  const terms=record.values['账期'],duration=!record.paymentTermsPending&&usable(terms)?String(paymentTerms(terms).v).normalize('NFKC').trim().match(/^(?:票到|月结)?\s*(\d+(?:\.0+)?)\s*(?:天|日)$/):null;
  const days=duration?Number(duration[1]):NaN;
  let reminder=record.paymentTermsPending?'账期待核对，确认账期后再显示参考付款日期。':'无法估算参考日期：请核实台账所属月份及明确的账期天数，再手工填写。';
  if(historyMonth&&Number.isSafeInteger(days)){
   const [year,month]=historyMonth.split('-').map(Number),estimated=new Date(Date.UTC(year,month-1,10)+days*86400000);
   if(Number.isFinite(estimated.getTime())&&estimated.getUTCFullYear()<=9999)reminder='参考付款日期：'+estimated.getUTCFullYear()+'年'+(estimated.getUTCMonth()+1)+'月'+estimated.getUTCDate()+'日（台账所属月份按'+year+'年'+month+'月10日＋账期'+days+'天估算）。仅供参考，请核实后填写并确认。';
  }
  issues.push({id,kind:'payment-date',inputType:'date',historyKey,historyMonth,ledgerMonth,missingHistoryFields,message:'应付时间和预估付款时间均为空（含缺少预估列）。请补填明确的付款日期并确认；日期写入本次导出的“预估时间”，原台账不修改，未补全不能下载。\n'+reminder,source:record.source,targetLabel:recordLabel(record),choices:[],multiple:false,resolved,selected:resolved?[raw]:[]});
  return resolved?parsed:empty();
 }
 function normalEstimate(target){
  const record=target.record,source=record.values,t=ledgerTables.find(t=>t.sheetName===record.source.sheet);
  // A populated payable date wins, including source text/errors which must not be replaced by an estimate.
  if(!blank(source['应付款时间']))return empty();
  const warn=(message,kind='date')=>issue('normal-estimate:'+record.id,kind,'预估时间：'+message,record);
  const invalid=c=>c?.t==='e'||c?.f&&(c.t==='z'||c.v==null||c.v==='');
  const estimateHeaders=NORMAL_ESTIMATE_HEADERS.filter(h=>t.map[h]!==undefined);
  if(!estimateHeaders.length||estimateHeaders.every(h=>blank(source[h])))return manualPaymentDate(record);
  if(estimateHeaders.length){
   if(estimateHeaders.length!==1){warn('存在多个预估时间列，请在源表保留唯一来源；本次留空。');return empty();}
   const header=estimateHeaders[0],original=source[header];
   if(invalid(original)){warn('“'+header+'”公式结果不可用，请在源表重算并保存；本次不推算。','formula');return cell(original.w||'公式结果不可用');}
   const monthOnly=typeof original.v==='string'&&/^\d{4}[年./-]\d{1,2}月?$/.test(str(original.v))||typeof original.v==='number'&&typeof original.z==='string'&&X.SSF.is_date(original.z)&&!/d/i.test(original.z.replace(/"[^"]*"/g,''));
   const parsed=date(typeof original.v==='string'?{...original,v:str(original.v).replace(/月$/,'')}:original,record.date1904,monthOnly);
   if(parsed.invalid)warn('“'+header+'”无法识别，保留原文；请补充完整日期或年月。');
   delete parsed.invalid;return parsed;
  }
 }
 function normalCell(target,key){
  if(key==='对公付款0A流程号'&&target.missingOA)return cell('未提交OA');
  if([...FLOW_FIELDS,'流程编号'].includes(key)&&(target.missingOA||norm(target.values['对公付款0A流程号']?.v).toUpperCase()==='未提交OA'))return empty();
  if(key==='跟单员')return cell(target.record.owner);
  if(key==='预估时间')return clone(normalDates.get(target.record.id).estimate);
  if(key==='申请付款的日期')return clone(normalDates.get(target.record.id).week);
  if(key==='是否对账'){
   return cell(hasPaymentOA(target.record)?'已对账':'未对账');
  }
  const original=key==='应付款时间'?target.record.values[key]:target.values[key];if(!original)return empty();
  if(key==='剩余金额'&&original.f&&target.values['已付金额']!==target.record.values['已付金额'])return clone(original);
  if(original.t==='e'||(original.f&&(original.v==null||original.v===''))){issue('cell:'+target.record.id+':'+key,'formula','“'+key+'”公式结果不可用，输出保留错误提示，请在源表重算后上传或确认保留。',target.record);return cell(original.w||'公式结果不可用');}
  if(key==='账期')return paymentTerms(original);
  if(['登记月份','开票时间','应付款时间'].includes(key)){
   const d=key==='应付款时间'?normalDueDate(original,target.record.date1904):date(original,target.record.date1904,key==='登记月份');
   if(d.invalid&&key==='开票时间'){
    const missingYear=/^\d{1,2}(?:月|[./-])\d{1,2}日?$/.test(norm(original.v));
    issue('date:'+target.record.id+':'+key,'date',missingYear?'“开票时间”为“'+str(original.v)+'”，缺少年份。请在源表补充完整年月日后重新上传；当前保留原文。':'“'+key+'”日期无法识别，保留原文。',target.record);
   }
   delete d.invalid;return d;
  }
  if(['开票金额','申请付款金额','合同总金额','已付金额','剩余金额'].includes(key)){
   const amount=money(original);
   const unit=currency(original)||(['申请付款金额','已付金额','剩余金额'].includes(key)?target.record.currency:'');
   if(amount.cents!==undefined)return amountCell(amount.cents,unit);
   if(amount.invalid)issue('cell:'+target.record.id+':'+key,'amount','“'+key+'”不是可用金额，保留原文。',target.record);
  }
  return {t:typeof original.v==='number'?'n':'s',v:original.v??'',...(original.z?{z:original.z}:{})};
 }
 const normalRows=normalObjects.map(t=>NORMAL_HEADERS.map(h=>h==='是否谈判付款'?cell('否'):normalCell(t,normalKey(h))));
 const rows=[];for(let r=negotiated.headerRow+1;r<=negotiated.range.e.r;r++)rows.push(negHeaders.map((_,c)=>clone(updateMap.get(X.utils.encode_cell({r,c}))||negotiated.sheet[X.utils.encode_cell({r,c})])));
 const updates=[...updateMap].map(([address,c])=>({address,cell:c}));
 const columnOrder=[...leadingColumns,...negHeaders.map((_,i)=>i).filter(c=>!leadingColumns.includes(c))];
 const managedColumns=[...new Set([...Object.entries(targetCols).filter(([key])=>!OWNER_HEADERS.includes(key)||key===negotiatedOwnerKey).map(([,c])=>c),...scheduleColumns])].sort((a,b)=>a-b);
 reviewRows.push(...highlightReviews);
 // Progress is application-grained: never deduplicate it or infer paid amounts from workflow status.
 const progressFlows=new Map();
 for(const r of flow.records)if(r.values['流程编号']?.t!=='e'){const id=flowId(r);if(!progressFlows.has(id))progressFlows.set(id,[]);progressFlows.get(id).push(r);}
 const sourcePosition=r=>r.source.file+' / '+r.source.sheet+' 第 '+r.source.row+' 行';
 const sourceText=c=>c?.t==='e'?c.w||'Excel错误':c?.f&&(c.v==null||c.v==='')?'公式结果不可用':str(c?.v);
 const progressEvidence=[],progressApplications=new Map(),paymentContexts=new Map(),oaPaidApplications=new Set();
 const batchText=r=>['核对说明','备注'].map(h=>usable(r.values[h])?str(value(r,h)):'').join('\n');
 const batchKey=r=>JSON.stringify([usd(r),classification(r).name,entity(value(r,'付款主体')),classification(r).cents?.toString()??r.id,applicationTypes.get(r)||'',applicationBatch(batchText(r))]);
 for(const r of applications.records){
  const ids=applicationIds(r);if(ids.length!==1||isReapplication(r))continue;
  if(!progressApplications.has(ids[0]))progressApplications.set(ids[0],[]);
  progressApplications.get(ids[0]).push(r);
 }
 for(const [id,records] of progressFlows){
  const apps=progressApplications.get(id)||[],events=[...new Map(records.flatMap(cashierPayments).map(e=>[e.key,e])).values()];
  const text=records.map(r=>sourceText(r.values['签字意见'])).join('\n');
  paymentContexts.set(id,{records,apps,events,batch:/分批|部分支付|部分付款/.test(text)||apps.some(r=>/分批|第[0-9零〇一二两三四五六七八九十百]+批/.test(norm(batchText(r))))||new Set(apps.map(batchKey)).size>1});
 }
 function batchPayment(application,id,oaFallback=false){
  const context=paymentContexts.get(id),info=classification(application);
  if(!context)return null;
  const smaller=info.cents>0n&&context.records.some(r=>money(r.values['付款金额']).cents>info.cents);
  if(!context.batch&&!smaller&&!oaFallback)return null;
  const {events,records,apps}=context,amount=info.cents;
  if(events.some(e=>e.cents!==undefined&&e.currency&&!sameCurrency(application,e)))return {paid:false,evidence:'出纳记录与申请币种不一致',review:'出纳记录与申请币种不一致，请核实美元金额。'};
  const exact=events.filter(e=>e.cents===amount&&amount>0n);
  const candidateApps=apps.filter(r=>sameCurrency(application,r)&&classification(r).name===info.name&&compatible(application,r,'付款主体')&&classification(r).cents===amount);
  const groups=new Set(candidateApps.map(batchKey));
  const identityConflict=!info.name||records.some(r=>payee(r)!==info.name||!compatible(application,{values:{付款主体:r.values['业务所属公司']}},'付款主体'));
  const oaAmounts=records.map(r=>money(r.values['付款金额']).cents);
  const archivedFullPayment=oaFallback&&!context.batch&&amount>0n&&oaAmounts.every(n=>n===amount)&&!events.some(e=>e.cents!==undefined&&e.cents!==amount)&&records.every(r=>norm(value(r,'流程状态'))==='归档');
  const amountConflict=oaAmounts.some(n=>n===undefined||n<=0n)||new Set(oaAmounts).size!==1;
  const excessAmount=amount>oaAmounts[0]||events.some(e=>e.cents>oaAmounts[0]);
  const conflictingEvent=events.some(e=>e.cents===undefined&&/撤销|撤回|退款|退回|退汇|冲正|作废|失败|未支付|未付款|未付|未完成|取消|未成功|不成功|未到账/.test(e.opinion));
  const comment=sourceBatchComments.get(application);
  if(oaFallback&&records.some(r=>{const c=r.values['签字意见'];return c?.t==='e'||c?.f&&(c.t==='z'||c.v==null||c.v==='');}))return {paid:false,evidence:'OA签字意见异常，无法核实付款依据',review:'OA签字意见异常，请重算并重新导出后核对本次付款。'};
  const reason=identityConflict?'OA收款单位与申请供应商不一致，或付款主体冲突':amountConflict?'同一OA付款金额为空、异常或存在冲突':amount===undefined||amount<=0n?'申请金额为空、异常或非正数':excessAmount?'申请或出纳支付金额超过OA付款金额':groups.size!==1?'同一金额对应多个申请批次，无法唯一归属':conflictingEvent?'出纳意见含未付、撤回或退汇等信息，需要确认支付是否有效':comment?.conflict?'谈判批注存在未支付、部分支付、退回或金额不一致的信息，请核实本批付款情况':exact.length>1?'存在多条同额出纳支付记录，无法唯一对应':!exact.length&&!archivedFullPayment?'未找到与本笔申请金额相等的明确出纳支付记录':'';
  const eventLabel=e=>e.time+'｜'+e.operator+'｜'+e.opinion+'｜'+sourcePosition({source:e.source});
  if(!oaFallback&&comment?.paid&&(!reason||reason==='未找到与本笔申请金额相等的明确出纳支付记录'))return {paid:true,evidence:'谈判批注付款依据：'+comment.text+'｜'+comment.source};
  if(!reason)return {paid:true,evidence:exact.length?'出纳支付依据：'+eventLabel(exact[0]):'OA归档整笔付款依据：'+id+'；申请与OA付款金额均为 '+centsText(amount,application.currency)+'｜'+sourcePosition(records[0])};
  if(reason==='未找到与本笔申请金额相等的明确出纳支付记录'&&sourceRedApplications.has(application))return {paid:false,evidence:'谈判表对应分批金额已标红，付款申请汇总有对应申请；缺少本批出纳支付依据，付款状态仍待核对。'};
  const evidence=(events.length?events.map(eventLabel).join('\n'):'无可明确识别金额和时间的出纳支付记录；OA来源：'+sourcePosition(records[0]))+(comment?.conflict?'\n谈判批注：'+comment.text+'｜'+comment.source:'');
  const action=comment?.conflict?'核实谈判表 '+comment.source+' 的人工批注及本批实际支付金额；批注有误请修正后重新上传，存在退汇等情况时同步核对出纳记录。':'请先确认是否为分批付款，再确认本次申请对应的批次及是否实际支付；核对该批出纳付款金额、时间，记录不完整时重新导出OA签字意见。';
  const label=oaFallback&&!context.batch&&!smaller?'OA付款':'分批付款';
  return {paid:false,evidence:label+'待核对：'+reason,review:label+'核对：申请金额 '+amountText(application.values['申请付款金额'],application.currency)+(applicationBatch(batchText(application))?'；第'+applicationBatch(batchText(application))+'批':'')+'。\n'+reason+'。\n出纳记录：'+evidence+'。\n需要处理：'+(label==='OA付款'?'核实对应OA的供应商、付款主体、金额和实际付款情况；没有明确付款依据时保留待核对。':action)};
 }
 // Application classification is authoritative; the new payable-date source starts on 2026-11-19.
 const progressRows=applications.records.map(application=>{
  let paymentEvidence='';
  const notes=[],ids=applicationIds(application),info=classification(application),reference=application.values[applicationOAField];
  const values=Object.fromEntries(PROGRESS_HEADERS.map(h=>[h,empty()]));
  for(const h of ['供应商名称','付款主体']){values[h]=cell(sourceText(application.values[h]));if(!usable(application.values[h]))notes.push(h+'为空或异常，请核实申请汇总');}
  values['对公付款OA号']={...cell(sourceText(reference).replace(/\r\n|[\r\n]/g,'；')),z:'@'};
  const amount=money(application.values['申请付款金额']);
  values['申请付款金额']=amount.cents===undefined?cell(sourceText(application.values['申请付款金额'])):amountCell(amount.cents,application.currency);
  if(amount.cents===undefined||amount.cents<0n)notes.push('申请付款金额为空或异常，请核实本次申请付款金额');
  function readDate(record,header,output){
   const raw=record.values[header],parsed=date(raw,record.date1904);
   if(parsed.invalid||parsed.v===''||raw?.t==='e'||(raw?.f&&(raw.t==='z'||raw.v==null||raw.v===''))){notes.push(output+'为空或无法识别，请核实 '+sourcePosition(record));return cell(sourceText(raw));}
   return parsed;
  }
  const applicationDate=readDate(application,'申请日期','申请日期');
  values['申请日期']=applicationDate.t==='n'?{...applicationDate,z:'yyyy-mm-dd'}:applicationDate;
  function locate(records,label,reportMissing=true,sharedOwner=false){
   let matches=info.name?records.filter(r=>sameCurrency(application,r)&&classification(r).name===info.name&&compatible(application,r,'付款主体')&&r.values['对公付款0A流程号']?.t!=='e'):[];
   if(ids.length)matches=matches.filter(r=>ids.length===1&&oas(r).length===1&&oas(r)[0]===ids[0]);
   else matches=matches.filter(r=>info.key&&classification(r).key===info.key);
   if(matches.length>1&&info.cents!==undefined){const exact=matches.filter(r=>classification(r).cents===info.cents);if(exact.length)matches=exact;}
   if(matches.length===1)return matches[0];
   if(sharedOwner&&ids.length===1&&matches.length>1&&usable(application.values['付款主体'])&&matches[0].owner&&matches.every(r=>r.owner===matches[0].owner&&usable(r.values['付款主体'])&&entity(value(r,'付款主体'))===entity(value(application,'付款主体')))){
    values['跟单员']=cell(matches[0].owner);return null;
   }
   if(matches.length||reportMissing)notes.push(label+(matches.length?'对应多笔记录（'+matches.slice(0,4).map(sourcePosition).join('；')+(matches.length>4?'；共 '+matches.length+' 笔':'')+'），请确认唯一来源':'未找到唯一对应记录，请核对 OA号、供应商、付款主体及金额'));
   return null;
  }
  // Missing ledger metadata stays blank; actual ambiguity and payment-evidence problems still need review.
  let type=applicationTypes.get(application);
  const ledgerMatch=locate(ledger,'跟单员/资金台账',false,applicationClass(type)?.source==='谈判付款表');
  if(ledgerMatch)values['跟单员']=cell(ledgerMatch.owner);
  if(applications.map['付款分类']===undefined){
   const negotiatedMatch=negotiatedObjects.some(t=>info.key&&classification(t.record).key===info.key||sameCurrency(application,t.record)&&ids.length===1&&oas(t.record).includes(ids[0])&&classification(t.record).name===info.name&&compatible(application,t.record,'付款主体'));
   type=negotiatedMatch||norm(value(ledgerMatch||{values:{}},'是否谈判付款'))==='是'?'谈判付款':ledgerMatch?'正常付款':'';
  }
  const category=applicationClass(type),fromNegotiated=category?.source==='谈判付款表';
  const applicationPayment=fromNegotiated?applicationEvent(application,'是否已付款'):null,oaFallback=applicationPayment?.state==='unknown';
  values['付款来源']=cell(category?(fromNegotiated&&category.label.includes('-')?'谈判付款表-'+category.kind:category.source):'');
  if(!category)notes.push('申请汇总付款分类为空或异常，请修正来源分类后重新上传');
  if(values['申请日期'].t==='n'){
   if(X.SSF.format('yyyy-mm-dd',values['申请日期'].v)>='2026-11-19')values['应付时间']=readDate(application,'应付款时间','应付时间');
   else{
    const dueRecord=fromNegotiated?locate(negotiatedObjects.map(t=>t.record),'应付时间/谈判付款'):category?ledgerMatch:null;
    if(dueRecord)values['应付时间']=readDate(dueRecord,'应付款时间','应付时间');
   }
  }
  const flowValues=Object.fromEntries(FLOW_FIELDS.map(h=>[h,[]]));let paymentStatus='待核对';
  if(!ids.length)notes.push('对公付款OA号为空或无法识别，请补充申请汇总流程编码');
  if(ids.length>1)notes.push('一笔申请含多个 OA号，请核实各流程付款进度及金额归属');
  for(const id of ids){
   const matches=progressFlows.get(id)||[],prefix=ids.length>1?id+'：':'';
   if(matches.some(r=>r.currency&&!sameCurrency(application,r))){
    notes.push('流程 '+id+' 的付款币种与申请金额不一致，请核实美元标识');continue;
   }
   const versions=[...new Map(matches.map(r=>[JSON.stringify(FLOW_FIELDS.map(h=>[norm(sourceText(r.values[h])),r.values[h]?.t==='e'||!!(r.values[h]?.f&&(r.values[h].v==null||r.values[h].v===''))])),r])).values()];
   if(versions.length!==1){
    notes.push(versions.length?'流程 '+id+' 的进度信息冲突，请核实 '+matches.slice(0,4).map(sourcePosition).join('；'):'OA流程表未找到 '+id+'，请核实编号或重新导出完整流程表（'+flow.name+' / '+flow.sheetName+'）');
    if(ids.length>1)for(const h of FLOW_FIELDS)flowValues[h].push(prefix+'待核对');
    continue;
   }
   const matched=versions[0],invalid=FLOW_FIELDS.filter(h=>matched.values[h]?.t==='e'||(matched.values[h]?.f&&(matched.values[h].v==null||matched.values[h].v==='')));
   for(const h of FLOW_FIELDS)flowValues[h].push(prefix+sourceText(matched.values[h]));
   const status=norm(value(matched,'流程状态')),executing=norm(value(matched,'当前节点'))==='办理人执行';
   const payment=category&&(!fromNegotiated||oaFallback)&&ids.length===1&&!isReapplication(application)?batchPayment(application,id,oaFallback):null;
   if(invalid.length)notes.push('流程 '+id+' 的'+invalid.join('、')+'为空或异常，请核实 '+sourcePosition(matched));
   else if(payment){
    paymentStatus=payment.paid?'已付款':'待核对';paymentEvidence=payment.evidence;
    if(payment.review)notes.push(payment.review);
   }else if(!executing&&!['归档','未归档'].includes(status))notes.push('流程 '+id+' 的流程状态为空或异常，请核实 '+sourcePosition(matched));
   else if(ids.length===1&&!fromNegotiated)paymentStatus=executing||status==='归档'?'已付款':'未付款';
  }
  if(fromNegotiated){
   const event=applicationPayment;
   if(!oaFallback)paymentStatus=event.state==='done'?'已付款':event.state==='no'?'未付款':'待核对';
   if(!paymentEvidence)paymentEvidence='申请汇总是否已付款：'+event.text+'｜'+sourcePosition(application);
   if(oaFallback&&paymentStatus==='已付款')oaPaidApplications.add(application);
   if(event.state==='invalid')notes.push('申请汇总“是否已付款”无法识别，请核实 '+sourcePosition(application)+' 的原值：'+event.text);
  }
  if(!category)paymentStatus='待核对';
  for(const h of FLOW_FIELDS)values[h]=cell(flowValues[h].join('\n'));
  values['是否已付款']=cell(isReapplication(application)?'重新申请':paymentStatus);
  progressEvidence.push(isReapplication(application)?'核对说明：重新申请':paymentEvidence);
  if(notes.length&&!isReapplication(application)){const source=application.source;reviewRows.push([cell(type||'待核对'),values['供应商名称'],values['付款主体'],values['申请付款金额'],cell('已提交'),cell('付款进度核对：'+(sourceText(reference)||'OA号空白')+'。\n'+[...new Set(notes.map(note=>note.replace(/[。；\s]+$/u,'')))].join('。\n')+'。'),cell(source.file),cell(source.sheet),cell(source.row),values['跟单员']]);}
  return PROGRESS_HEADERS.map(h=>values[h]);
 });
 // Summary-only fields stay outside the managed source columns.
 const summaryColumns=names=>negotiated.headers.flatMap((h,c)=>names.includes(norm(h))?[c]:[]);
 const classificationColumns=summaryColumns(['是否谈判分批']),ownerColumn=negotiated.map[negotiatedOwnerKey];
 if(summaryTargets.length&&classificationColumns.length!==1)issue('summary-classification-header:'+selected,'missing-header',(classificationColumns.length?'存在多个':'缺少')+'“是否谈判分批”列，新汇总表分类留空；请核实来源分类后重新上传，或确认保留空白。',headerRecord(negotiated),[{value:'keep',label:'新汇总表分类留空，保留全部记录'}]);
 const dateListCell=dates=>dates.length===1?{...date(cell(dates[0]),false),z:'yyyy-mm-dd'}:{...cell(dates.join('\n')),z:'@'};
 function summaryPayments(target){
  const notes=[],r=target.record.r,detailColumn=negotiated.map['谈判明细'];let entries=[],complete=false;
  if(detailColumn!==undefined){
   const address=X.utils.encode_cell({r,c:detailColumn}),source=negotiated.sheet[address];
   if(summaryInvalid(source)||mergedAt(r,detailColumn))notes.push(address+'谈判明细公式结果不可用或属于合并范围，付款日期与金额未提取');
   else if(str(source?.v)){
    const parsed=FundsTotalValidation.parseDetailLines(str(source.v),month=>summaryYears.get(month)||new Set(),money,address,target.record.currency);
    entries=parsed.entries;complete=parsed.complete;notes.push(...parsed.issues);
    for(const entry of entries)if(entry.validDate&&entry.day===null)notes.push(address+'第'+entry.line+'笔只有月份，缺少具体日，未自动补为某一天');
   }
  }
  // Invalid details retain their own review row; a missing amount is never replaced by the OA total.
  const byDate=new Map();
  for(const entry of entries){
   const stamp=entry.validDate&&entry.day!==null?entry.year+'-'+String(entry.month).padStart(2,'0')+'-'+String(entry.day).padStart(2,'0'):'';
   const key=stamp||'invalid:'+entry.line;
   if(!byDate.has(key))byDate.set(key,{stamp,cents:0n,amountValid:true,batches:[]});
   const group=byDate.get(key);if(entry.cents===undefined)group.amountValid=false;else group.cents+=entry.cents;
  }
  const groups=[...byDate.values()];
  if(!groups.length)groups.push({stamp:'',amountValid:false,batches:[]});
  for(const group of groups)if(group.amountValid&&(group.cents>BigInt(Number.MAX_SAFE_INTEGER)||group.cents< -BigInt(Number.MAX_SAFE_INTEGER))){group.amountValid=false;notes.push(group.stamp+'同日明细合计超出安全金额范围，未输出近似金额');}
  const plans=[];let invalidPlan=false;
  for(const batch of batchPlansByRow.get(r)||[]){
   const headAddress=X.utils.encode_cell({r:negotiated.headerRow,c:batch.c}),header=negotiated.sheet[headAddress],parsed=date(header,negotiated.date1904);
   if(batch.amount===undefined||batch.merged||summaryInvalid(header)||parsed.invalid||parsed.v===''){invalidPlan=true;notes.push(batch.address+'付款计划金额、合并范围或表头 '+headAddress+' 日期需核实，未用于日期和状态匹配');continue;}
   plans.push({...batch,stamp:X.SSF.format('yyyy-mm-dd',parsed.v)});
  }
  const eligible=groups.filter(g=>g.stamp&&g.amountValid),used=new Set();
  function assign(candidates){
   const claims=new Map();for(const [,matches]of candidates)for(const plan of matches)claims.set(plan.address,(claims.get(plan.address)||0)+1);
   for(const [group,matches]of candidates)if(matches.length&&matches.every(p=>claims.get(p.address)===1&&!used.has(p.address))){group.batches=matches;for(const p of matches)used.add(p.address);}
  }
  // First use both the amount and the expected application week, then unique remaining amounts.
  assign(eligible.map(group=>{
   const week=paymentWeek(cell(group.stamp),false,1).v.replace(/\//g,'-').replace(/周$/,''),dated=plans.filter(p=>p.stamp===week),exact=dated.filter(p=>p.amount===group.cents);
   return [group,exact.length===1?exact:dated.length&&dated.reduce((sum,p)=>sum+p.amount,0n)===group.cents?dated:[]];
  }));
  assign(eligible.filter(g=>!g.batches.length).map(group=>{const exact=plans.filter(p=>!used.has(p.address)&&p.amount===group.cents);return [group,exact.length===1?exact:[]];}));
  const remaining=eligible.filter(g=>!g.batches.length),unassigned=plans.filter(p=>!used.has(p.address));
  if(remaining.length===1&&complete&&groups.every(g=>g.stamp&&g.amountValid)&&!invalidPlan&&unassigned.length&&unassigned.reduce((sum,p)=>sum+p.amount,0n)===remaining[0].cents)remaining[0].batches=unassigned;
  if(notes.length)issue('summary-dates:'+target.record.id,'summary-date','新汇总表按日期拆分，以下来源需核实；未知金额或日期保留空白：\n'+[...new Set(notes)].join('\n'),target.record,[{value:'keep',label:'保留已识别内容，异常明细保留待核对行'}]);
  if(complete&&!invalidPlan&&eligible.length===groups.length){
   for(const group of groups){
    const [batch]=group.batches;
    if(group.batches.length===1&&batch.amount===group.cents)plannedMonths.set(batch.address,group.stamp.slice(0,7));
   }
  }
  return groups;
 }
 function summaryBatchStates(batch){
  const linked=applications.records.filter(r=>applicationBatchMatches[r.id]?.address===batch.address);
  if(!linked.length||linked.some(r=>!applicationBatchMatches[r.id].unique))return ['待核对','待核对'];
  const paid=linked.filter(r=>!isReapplication(r)).map(r=>oaPaidApplications.has(r)?'done':applicationEvent(r,'是否已付款').state);
  return ['是',paid.length&&paid.every(s=>s==='no')?'否':paid.includes('done')&&!paid.some(s=>s==='no'||s==='invalid')?'是':'待核对'];
 }
 const negotiatedSummaryRows=summaryTargets.flatMap(target=>{
  const read=c=>negotiated.sheet[X.utils.encode_cell({r:target.record.r,c})];
  const flag=classificationColumns.length===1?read(classificationColumns[0]):null,kind=summaryInvalid(flag)?'':norm(flag?.v);
  if(classificationColumns.length===1&&!['是','否'].includes(kind))issue('summary-classification:'+target.record.id,'classification','“是否谈判分批”为空或异常，新汇总表分类留空；请核实本行，不能自动判为正常付款。',target.record,[{value:'keep',label:'新汇总表分类留空，保留本条记录'}]);
  const fields=['跟单员','供应商名称','付款主体','对公付款0A流程号','摘要'];
  const values=fields.map(key=>{
   const original=key==='跟单员'?(ownerColumn!==undefined?read(ownerColumn):null):target.values[key];
   if(summaryInvalid(original)){
    issue('summary-value:'+target.record.id+':'+key,'summary-value','“'+key+'”公式结果不可用，新汇总表保留错误提示；请重新计算并保存来源文件。',target.record);
    return cell(original?.t==='e'?original.w||'源单元格错误':'公式结果不可用');
   }
   return {t:'s',v:String(original?.v??''),z:'@'};
  });
  const prefix=[cell(kind==='是'?'谈判付款-谈判付款表':kind==='否'?'正常付款-谈判付款表':''),...values];
  return paymentsByTarget.get(target).map(group=>{
   const states=group.batches.map(summaryBatchStates),status=index=>states.length&&states.every(s=>s[index]==='是')?'是':states.length&&states.every(s=>s[index]==='否')?'否':'待核对';
   return [...prefix,group.amountValid?amountCell(group.cents,target.record.currency):empty(),dateListCell(group.stamp?[group.stamp]:[]),dateListCell([...new Set(group.batches.map(b=>b.stamp))]),cell(status(0)),cell(status(1))];
  });
 });
 return {negotiatedSummaryHeaders:[...NEGOTIATED_SUMMARY_HEADERS],negotiatedSummaryRows,totalValidation:FundsTotalValidation.build(negotiated,money),progressHeaders:[...PROGRESS_HEADERS],progressRows,progressEvidence,normalHeaders:[...NORMAL_HEADERS],normalRows,reviewHeaders:[...REVIEW_HEADERS],reviewRows,applicationComments,batchComments,applicationBatchMatches,manualBatchCells:[...manualBatchCells],highlights:{negotiatedCells:[...highlightedNegotiated],negotiatedPaidCells:[...highlightedPaid],normalRows:[...highlightedNormal]},negotiated:{sheetName:selected,headerRow:negotiated.headerRow,headerTopRow:negotiated.headerTopRow,headerBands,sourceRange:negotiated.range,batchLayout,batchPlans,batchYearAdjustments,headers:negHeaders,rows,updates,columnOrder,leadingColumns,managedColumns},issues,stats:{usdNormalRows:normal.filter(usd).length,usdNegotiatedRows:summaryTargets.filter(t=>usd(t.record)).length,normalRows:normalRows.length,negotiatedRows:negotiated.records.length,ledgerRows:ledger.length,negotiatedLedgerRows,excludedNormalRows,unclassifiedLedgerRows:ledger.length-negotiatedLedgerRows-normalRows.length-excludedNormalRows,applications:applications.records.length,oaFlows:flows.size,oaConsistent,oaMatched,pending:issues.filter(i=>!i.resolved).length}};
}
return {USD_FORMAT,PEOPLE,PROGRESS_HEADERS,NEGOTIATED_SUMMARY_HEADERS,OUTPUT_SHEETS,TOTAL_VALIDATION_HEADERS,outputSheetPlan,PAYMENT_HEADERS,NORMAL_HEADERS,NORMAL_HIDDEN_HEADERS,ADDED_HEADERS,FLOW_FIELDS,DATE_FORMAT,negotiatedSheets,supplierDirectoryTable,applicationPaymentStats,build,money,formatReviewText,applicationClass,parsePaymentDate};
});
