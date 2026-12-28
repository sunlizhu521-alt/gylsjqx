const test=require('node:test'),assert=require('node:assert/strict'),C=require('../funds-core.js');
const {fixture,book,set,ID,AH,NH}=require('./funds-progress-fixtures.cjs');

function sample({paid='2026-12-21',note='',dates=['12月25日','1月25日'],plans=['2026-12-14','2027-01-18']}={}){
 const input=fixture(),total=1429593;
 const detail='1、11月25日－29,593.00\n2、'+dates[0]+'－700,000.00\n3、'+dates[1]+'－700,000.00';
 input.negotiated.book=book('谈判付款',[
  [...NH.slice(0,12),'2026-11-16',...plans,'是否谈判分批','跟单员'],
  ['合成供应商1','迈德斯特',ID(1),total,0,total,'否','2026-11-25','',detail,total,'一致',29593,700000,700000,'是','李奇']
 ]);
 input.applications.book=book('付款申请汇总',[
  [...AH,'核对说明','是否已付款','应付时间'],
  ['2026-12-16','合成供应商1','迈德斯特',ID(1),700000,'谈判付款-谈判付款表',note,paid,'2026-12-24']
 ]);
 for(const row of [2,6])set(input,'oa','付款金额',row,total);
 for(const header of ['申请付款金额','剩余金额'])set(input,'ledger',header,2,total,'对账明细-李奇');
 return input;
}
function expectPaid(result,address){
 assert.deepEqual(result.applicationBatchMatches['付款申请汇总!2'],{address,unique:true});
 assert.deepEqual(result.highlights.negotiatedPaidCells,[address]);
 assert.equal(result.progressRows[0].at(-1).v,'已付款');
 assert(!result.reviewRows.some(row=>row[5].v.includes('同额批次缺少唯一付款归属')));
}

test('同额七十万按实际付款年月匹配谈判明细，旧待核对批注不阻止确认本期',()=>{
 const input=sample({paid:46377});
 input.negotiated.book.Sheets.谈判付款.N2.c=[{a:'付款节奏跟进',t:'申请日期（付款节奏跟进）：2026年12月16日（批次归属待核对）\n付款时间（付款节奏跟进）：未记录'}];
 const before=JSON.stringify(input),result=C.build(input);
 expectPaid(result,'N2');
 assert.match(result.batchComments.N2[3],/2026年12月21日/);
 assert.deepEqual(result.negotiatedSummaryRows.map(row=>row.at(-1).v),['待核对','是','待核对']);
 assert.equal(JSON.stringify(input),before);
});
test('跨年且两笔申请均在付款上月时，按谈判付款月份定位，不拿申请表头月份代替',()=>{
 const options={dates:['2026年12月10日','2027年1月7日'],plans:['2026-11-30','2026-12-28']};
 expectPaid(C.build(sample({...options,paid:'2026-12-21'})),'N2');
 expectPaid(C.build(sample({...options,paid:'2027-01-08'})),'O2');
});
test('同月存在两笔同额、无对应年份、缺月或日期无效时，不能猜测已付批次',()=>{
 for(const options of [
  {dates:['12月10日','12月25日'],plans:['2026-11-30','2026-12-14']},
  {paid:'2027-12-21'},{paid:'已付款'},{paid:''},{paid:0},{paid:'2026-12-32'}
 ]){
  const result=C.build(sample(options));
  assert.deepEqual(result.highlights.negotiatedPaidCells,[],JSON.stringify(options));
  if(options.paid==='已付款')assert.equal(result.progressRows[0].at(-1).v,'已付款');
 }
});
test('同月另有未分配计划列的同额谈判明细，不把已分配的一笔误认为唯一候选',()=>{
 const input=sample();
 input.negotiated.book.Sheets.谈判付款.J2.v+='\n4、12月10日－700,000.00';
 assert.deepEqual(C.build(input).highlights.negotiatedPaidCells,[]);
});
test('明确批号或可靠申请日期批注优先于实际付款月份',()=>{
 expectPaid(C.build(sample({note:'第3批'})),'O2');
 const input=sample();
 input.negotiated.book.Sheets.谈判付款.O2.c=[{a:'人工',t:'申请日期（付款节奏跟进）：2026年12月16日'}];
 expectPaid(C.build(input),'O2');
});
test('同一 OA 两笔同额跨月申请各自落到对应金额格，重复上传保持一致',()=>{
 const input=sample(),sheet=input.applications.book.Sheets.付款申请汇总;
 sheet.A3={t:'s',v:'2027-01-19'};
 for(const key of ['B','C','D','E','F'])sheet[key+3]={...sheet[key+2]};
 sheet.H3={t:'s',v:'2027-01-22'};sheet['!ref']='A1:I3';
 for(let pass=0;pass<2;pass++){
  const result=C.build(input);
  assert.deepEqual(result.highlights.negotiatedPaidCells,['N2','O2']);
  assert.match(result.batchComments.N2[3],/2026年12月21日/);
  assert.match(result.batchComments.O2[3],/2027年1月22日/);
  assert(!result.reviewRows.some(row=>row[5].v.includes('重复提交')));
  for(const a of ['N2','O2'])input.negotiated.book.Sheets.谈判付款[a].c=[{a:'付款节奏跟进',t:result.batchComments[a].join('\n')}];
 }
});
test('批次有人工退款说明、其他申请日期或同批否定记录时不按月份标红',()=>{
 for(const text of ['已退款','申请日期（付款节奏跟进）：2026年12月1日']){
  const input=sample();input.negotiated.book.Sheets.谈判付款.N2.c=[{a:'人工',t:text}];
  assert.deepEqual(C.build(input).highlights.negotiatedPaidCells,[]);
 }
 const input=sample(),sheet=input.applications.book.Sheets.付款申请汇总;
 for(const key of ['A','B','C','D','E','F'])sheet[key+3]={...sheet[key+2]};
 sheet.H3={t:'s',v:'否'};sheet['!ref']='A1:I3';
 assert.deepEqual(C.build(input).highlights.negotiatedPaidCells,[]);
});
test('申请表付款栏统计按单元格原值计算，缺列和未填写分开显示',()=>{
 const input=sample();
 assert.equal(C.applicationPaymentStats(fixture().applications),null);
 for(const [paid,count,blank]of [['已付款',1,0],['是',1,0],[46377,1,0],['',0,1],['否',0,0],[0,0,0],['2026-12-32',0,0],[{t:'e',v:23},0,0]]){
  set(input,'applications','是否已付款',2,paid);
  assert.deepEqual(C.applicationPaymentStats(input.applications),{total:1,paid:count,blank});
 }
});
