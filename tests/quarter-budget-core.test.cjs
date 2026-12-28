const test=require('node:test'),assert=require('node:assert/strict');
const X=require('../vendor/xlsx.full.min.js'),C=require('../quarter-budget-core.js');
const H=C.HEADERS,serial=s=>(Date.parse(s+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
const names={negotiated:'谈判付款付款表付款节奏',ledger:'正常付款',budget:'预估预算',manualBudget:'Sheet1'};
const source=(role,rows,name=role)=>({book:{SheetNames:[names[role]],Sheets:{[names[role]]:X.utils.aoa_to_sheet([H,...rows])}},filename:name+'.xlsx',fingerprint:name});
const row=(change={})=>{const o={month:serial('2026-12-01'),supplier:'合成供应商',subject:'合成主体',oa:'MDST-DGFK20261110001',summary:'合成货款',amount:100,status:'待核对',notes:'',category:'',owner:'合成跟单员',excluded:'否',...change};return [o.month,o.supplier,o.subject,o.oa,o.summary,o.amount,o.status,o.notes,o.category,o.owner,o.excluded];};
const inputs=(n=[],l=[],b=[],m)=>({negotiated:source('negotiated',n),ledger:source('ledger',l),budget:source('budget',b),...(m?{manualBudget:source('manualBudget',m)}:{})});
const build=(i,o={})=>C.build(i,{budgetStartMonth:'2026-12',...o});
const roleRows=(result,role)=>result.records.filter(r=>r.source.role===role);
const blocking=result=>result.issues.filter(i=>i.blocking&&!i.resolved);
function schedule(rows){
 const H=['供应商','付款主体','对公付款0A流程号','谈判明细',serial('2026-12-07'),serial('2026-12-21'),'摘要'];
 const sheet=X.utils.aoa_to_sheet([H,...rows]);sheet.E1.z=sheet.F1.z='yyyy-mm-dd';
 return {book:{SheetNames:['谈判付款'],Sheets:{'谈判付款':sheet}},filename:'schedule.xlsx',fingerprint:'schedule'};
}

test('预算起月优先人工选择、其次手工唯一月份，否则按北京时间下月且跨年',()=>{
 const i=inputs([],[],[],[row({month:serial('2027-02-15')})]);
 assert.equal(C.resolveBudgetStartMonth(i),'2027-02');assert.equal(C.resolveBudgetStartMonth(i,{budgetStartMonth:'2026-12'}),'2026-12');
 assert.equal(C.resolveBudgetStartMonth({}, {now:'2026-12-31T16:01:00Z'}),'2027-02');
 assert.equal(C.resolveBudgetStartMonth({}, {now:'2026-11-30T15:59:00Z'}),'2026-12');
 assert.throws(()=>C.resolveBudgetStartMonth(i,{budgetStartMonth:'2026-13'}),/预算起月/);
 assert.throws(()=>C.resolveBudgetStartMonth({}, {now:'invalid'}),/日期无效/);
});
test('四槽契约拒绝旧模式和旧独立依据，三个主来源必需',()=>{
 assert.throws(()=>build({}),/上传/);
 assert.throws(()=>build({...inputs(),existing:source('manualBudget',[])}),/已取消/);
 assert.throws(()=>build({...inputs(),evidence:source('ledger',[])}),/已取消/);
 assert.throws(()=>build(inputs(),{mode:'existing'}),/已取消/);
 assert.equal(build(inputs()).canExport,true);assert.equal(build(inputs()).comparison,null);
});
test('跨来源按OA、供应商、主体、年月、金额逐笔去重，保留最多来源的分期次数和零金额',()=>{
 const result=build(inputs([row(),row({amount:0,oa:'ZERO001'})],[row(),row(),row({amount:0,oa:'ZERO001'})],[row(),row(),row()]));
 assert.equal(result.records.length,4);assert.equal(result.deleted.length,4);assert.deepEqual(result.records.map(r=>r.cents).sort((a,b)=>a-b),[0,10000,10000,10000]);
 assert.equal(result.summary.totals.totalCents,30000);assert.equal(roleRows(result,'negotiated').length,2);
 assert.equal(new Set(result.records.map(r=>r.id)).size,4);
});
test('相同OA与金额但月份、供应商、主体或明确摘要不同不自动删除',()=>{
 for(const change of [{month:serial('2027-01-01')},{supplier:'不同供应商'},{subject:'不同主体'},{summary:'另一笔货款'}]){
  const result=build(inputs([row()],[row(change)]));assert.equal(result.deleted.length,0,JSON.stringify(change));assert.equal(result.records.length,2);
 }
 const result=build(inputs([row({month:null})],[row({month:null})]));assert.equal(result.deleted.length,0,'未知月份不能作为相同年月');
});
test('主体全称与简称可核对，不跨供应商合并，去重明细保留双方来源',()=>{
 const result=build(inputs([row({subject:'浙江迈德斯特医疗器械科技有限公司'})],[row({subject:'迈德斯特'})]));
 assert.equal(result.deleted.length,1);assert.equal(result.deleted[0].kept.length,1);assert.equal(result.deleted[0].record.source.role,'ledger');
 assert.match(result.records[0].notes,/来源：negotiated.xlsx/);assert.match(result.records[0].notes,/第2行/);
});
test('同一物理文件上传不同槽位不会因记录ID相同误删保留项',()=>{
 const one=source('budget',[row()],'same-file'),i=inputs();i.negotiated=one;i.budget=one;
 const result=build(i);assert.equal(result.records.length,1);assert.equal(result.deleted.length,1);assert.notEqual(result.records[0].id,result.deleted[0].record.id);assert.equal(result.records[0].source.role,'negotiated');
});
test('手工普通记录仅作对比、预估分类或明确备注才纳入；原分类及来源保留',()=>{
 const manual=[row({amount:500,status:'已支付',category:'正常付款-正常对账表'}),row({oa:'',amount:2000000,supplier:'多家供应商',category:'正常付款-预估付款'}),row({oa:'',amount:14892,supplier:'预估供应商',category:'正常付款-正常对账表',notes:'此款为预估'})];
 const input=inputs([],[],[],manual),before=JSON.stringify(input),result=build(input);
 assert.equal(result.records.length,2);assert.equal(result.summary.totals.totalCents,201489200);assert.equal(result.summary.totals.paidCents,0);
 assert(result.records.every(r=>r.category==='正常付款-预估付款'));assert.match(result.records[1].notes,/原分类：正常付款-正常对账表/);assert.match(result.records[1].notes,/manualBudget.xlsx.*Sheet1.*第4行/);
 assert.equal(result.comparison.totals.manualCents,201539200);assert.equal(result.comparison.totals.systemCents,201489200);assert.equal(result.comparison.totals.differenceCents,-50000);assert.equal(JSON.stringify(input),before);
});
test('仅手工普通行明确保留后补入预算，同id逐笔一致，清空选择恢复仅对比',()=>{
 const i=inputs([],[],[],[row({supplier:'仅手工供应商',category:'正常付款-正常对账表',status:'已支付',notes:'原备注不可丢失'})]),before=JSON.stringify(i),initial=build(i),manual=initial.manualRecords[0],id=manual.id;
 assert.equal(initial.records.length,0);assert.equal(initial.comparison.rows[0].status,'仅手工有');assert.equal(manual.isForecast,false);
 const decisions={[id]:{excluded:'否',reason:'人工确认本月需要支付'}},saved=JSON.stringify(decisions),kept=build(i,{decisions});
 assert.equal(kept.records.length,1);assert.equal(kept.records[0].id,id);assert.equal(kept.records[0].category,manual.category);assert.equal(kept.records[0].amount,manual.amount);assert.deepEqual(kept.records[0].source,manual.source);assert.equal(kept.records[0].status,'待核对');assert.match(kept.records[0].notes,/原备注不可丢失/);assert.match(kept.records[0].notes,/人工确认本月需要支付/);
 assert.deepEqual(kept.comparison.totals,{systemCents:10000,manualCents:10000,differenceCents:0});assert.equal(kept.summary.totals.paidCents,0);assert.equal(kept.comparison.rows[0].systemRecordId,id);assert.equal(kept.comparison.rows[0].manualRecordId,id);assert.equal(kept.comparison.rows[0].status,'一致');assert.equal(kept.canExport,true);assert.deepEqual(kept.manualRecords,initial.manualRecords);
 assert.equal(build(i,{decisions:{[id]:{reason:'仅记录备注，尚未选择'}}}).records.length,0);assert.equal(build(i,{decisions:{}}).records.length,0);assert.equal(build(i,{decisions:{}}).comparison.rows[0].status,'仅手工有');assert.equal(JSON.stringify(decisions),saved);assert.equal(JSON.stringify(i),before);assert.deepEqual(build(inputs()).manualRecords,[]);
});
test('仅手工普通行剔除保留审计记录但不计系统，手工基准和原备注不变',()=>{
 const i=inputs([],[],[],[row({category:'正常付款-正常对账表',notes:'手工原备注'})]),initial=build(i),id=initial.manualRecords[0].id,result=build(i,{decisions:{[id]:{excluded:'是',reason:'本月不支付'}}});
 assert.equal(result.records.length,1);assert.equal(result.records[0].excluded,'是');assert.equal(result.records[0].amount,100);assert.match(result.records[0].notes,/本月不支付/);assert.equal(result.summary.totals.totalCents,0);assert.deepEqual(result.comparison.totals,{systemCents:0,manualCents:10000,differenceCents:-10000});assert.equal(result.comparison.rows[0].systemRecordId,'');assert.equal(result.comparison.rows[0].manualRecordId,id);assert.equal(result.comparison.rows[0].status,'仅手工有');assert.deepEqual(result.manualRecords,initial.manualRecords);assert.equal(result.canExport,true);
});
test('手工普通行补入保留零金额，空金额无论保留剔除均不得把手工基准按零通过',()=>{
 for(const amount of [0,null]){
  const i=inputs([],[],[],[row({amount,category:'正常付款-正常对账表'})]),initial=build(i),id=initial.manualRecords[0].id;
  for(const excluded of ['否','是']){
   const result=build(i,{decisions:{[id]:{excluded,reason:'已人工核对本行'}}});assert.equal(result.records.length,1);assert.equal(result.records[0].amount,amount);assert.equal(result.manualRecords[0].amount,amount);assert.equal(result.canExport,amount===0);assert.equal(result.comparison.totals.manualCents,amount===0?0:null);
   if(amount===null)assert(result.comparison.rows.some(r=>r.status==='金额待核对'&&r.differenceCents===null));else assert.equal(result.comparison.totals.differenceCents,0);
  }
 }
});
test('人工补入普通手工行仅采用现有付款证据，不沿用手工已付状态且不被OA自动删除',()=>{
 for(const status of ['已支付','未支付']){
  const i=inputs([],[row({status,category:'正常付款-正常对账表'})],[],[row({status:status==='已支付'?'未支付':'已支付',category:'正常付款-正常对账表'})]),initial=build(i),ledgerId=initial.records[0].id,manualId=initial.manualRecords[0].id;
  const decisions={[ledgerId]:{excluded:'是',reason:'改用手工补入行'},[manualId]:{excluded:'否',reason:'核对后保留手工版本'}},result=build(i,{decisions}),manual=roleRows(result,'manualBudget')[0];
  assert.equal(result.records.length,2);assert.equal(result.deleted.length,0);assert.equal(manual.id,manualId);assert.equal(manual.status,status);assert.equal(result.summary.totals.totalCents,10000);assert.equal(result.summary.totals.paidCents,status==='已支付'?10000:0);assert.equal(result.comparison.rows.length,1);assert.equal(result.comparison.rows[0].systemRecordId,manualId);assert.equal(result.comparison.rows[0].manualRecordId,manualId);assert.equal(result.canExport,true);
 }
 const i=inputs([],[row({category:'正常付款-正常对账表'})],[],[row({category:'正常付款-谈判付款表'})]),initial=build(i),id=initial.manualRecords[0].id;
 for(const excluded of ['否','是']){
  const result=build(i,{decisions:{[id]:{excluded,reason:'按原分类确认'}}});assert.equal(result.records.length,2);assert.equal(result.deleted.length,0);assert.equal(roleRows(result,'manualBudget')[0].category,'正常付款-谈判付款表');assert.equal(roleRows(result,'manualBudget')[0].excluded,excluded);assert(result.issues.some(i=>i.type==='duplicate'));
 }
});
// An independent review note in the old cache preserves the original two sources.
function previouslyReviewed(i){
 const id=build(i).manualRecords[0].id;
 return build(i,{decisions:{[id]:{reason:'原独立核对说明',excluded:''}}});
}
test('无OA预估唯一匹配仅计一次，既有独立保留或剔除的选择仍有效',()=>{
 const i=inputs([],[],[row({oa:'',amount:14892})],[row({oa:'',amount:14892,category:'正常付款-正常对账表',notes:'此款为预估'})]);
 const fresh=build(i);assert.equal(fresh.records.length,1);assert.equal(fresh.comparison.rows[0].status,'一致');assert.equal(fresh.summary.totals.totalCents,1489200);
 let result=previouslyReviewed(i);assert.equal(result.records.length,2);assert.equal(result.deleted.length,0);assert.equal(result.canExport,false);assert.equal(blocking(result).filter(i=>i.type==='comparison').length,1);assert(result.issues.some(i=>i.type==='duplicate'&&!i.blocking));
 const [a,b]=result.records;result=build(i,{decisions:{[a.id]:{excluded:'否'},[b.id]:{excluded:'是',reason:'与预估模板同笔'}}});
 assert.equal(result.canExport,true);assert.equal(result.summary.totals.totalCents,1489200);assert.equal(result.comparison.totals.differenceCents,0);assert.match(result.records[1].notes,/与预估模板同笔/);
 result=build(i,{decisions:{[a.id]:{excluded:'否'},[b.id]:{excluded:'否'}}});assert.equal(result.canExport,true);
 result=build(i,{decisions:{[a.id]:{excluded:'否',reason:'第一笔独立订单'},[b.id]:{excluded:'否',reason:'第二笔独立订单'}}});assert.equal(result.canExport,true);assert.equal(result.summary.totals.totalCents,2978400);
 result=build(i);assert.equal(result.canExport,true,'清空选择恢复唯一配对');
});
test('备注预估已唯一登记到台账时恢复原分类，只作对比且不重复增加系统预算',()=>{
 const common={supplier:'佛山市祥和医疗器械有限公司',subject:'国源',oa:'',category:'正常付款-正常对账表'};
 const ordinary=row({...common,amount:221760,summary:'2026年10月货款'}),registered=row({...common,month:serial('2026-12-18'),amount:14820,summary:'配件款',notes:'台账原备注'});
 const manual=row({...common,month:serial('2026-12-18'),amount:14820,summary:'配件款',notes:'上周五没登记，此款为预估'});
 const i=inputs([],[ordinary,registered],[],[ordinary,manual]),before=JSON.stringify(i),result=build(i);
 assert.equal(result.records.length,2);assert.equal(roleRows(result,'manualBudget').length,0);assert.equal(result.deleted.length,0);assert(!result.issues.some(i=>i.type==='duplicate'));assert.equal(result.canExport,true);
 assert.equal(result.summary.totals.totalCents,23658000);assert.deepEqual(result.comparison.totals,{systemCents:23658000,manualCents:23658000,differenceCents:0});
 assert.equal(result.comparison.rows.length,2);assert(result.comparison.rows.every(r=>r.category===common.category&&r.manualSources.length===1&&r.systemSources.length===1));
 assert.match(result.records[1].notes,/台账原备注/);assert.equal(JSON.stringify(i),before,'来源文件和原备注保持不变');
});
test('唯一同供应商同金额的手工预估按系统分类，供应商未知、金额异常或跨月时独立保留',()=>{
 const base={oa:'',category:'正常付款-正常对账表',notes:'此款为预估'};
 for(const change of [{supplier:'另一供应商'},{month:serial('2027-01-01')},{amount:101}]){
  const result=build(inputs([],[row({...base,notes:''})],[],[row({...base,...change})]));
  assert.equal(roleRows(result,'manualBudget').length,1,JSON.stringify(change));assert.equal(roleRows(result,'manualBudget')[0].category,'正常付款-预估付款');
 }
 for(const change of [{supplier:'多家供应商'},{month:null},{amount:null},{amount:'错误金额'}]){
  const result=build(inputs([],[row({...base,...change,notes:''})],[],[row({...base,...change})]));
  assert.equal(roleRows(result,'manualBudget').length,1,JSON.stringify(change));
 }
 for(const change of [{subject:'另一主体'},{summary:'另一期货款'},{category:'正常付款-谈判付款表'},{category:'正常付款-预估付款'},{category:'预估付款'},{category:''},{category:'自定义分类'},{subject:'待核对'},{summary:''}]){
  const result=build(inputs([],[row({...base,notes:''})],[],[row({...base,...change})]));
  assert.equal(result.records.length,1,JSON.stringify(change));assert.equal(result.records[0].category,base.category);
  assert.equal(result.comparison.rows[0].status,'一致');assert.equal(result.summary.totals.totalCents,10000);
 }
 const unmatched=build(inputs([],[],[],[row(base)]));assert.equal(roleRows(unmatched,'manualBudget').length,1);
 const zero=build(inputs([],[row({...base,amount:0,notes:''})],[],[row({...base,amount:0})]));assert.equal(roleRows(zero,'manualBudget').length,0);assert.equal(zero.comparison.totals.differenceCents,0);
 const normalized=build(inputs([],[row({...base,supplier:'甲供应商',subject:'国源',notes:''})],[],[row({...base,supplier:' 甲供应商\r',subject:'杭州国源养老科技有限公司'})]));assert.equal(roleRows(normalized,'manualBudget').length,0);
});
test('备注预估的非空OA原文冲突不能忽略，空白及未提交OA不构成冲突',()=>{
 const base={category:'正常付款-正常对账表',notes:'此款为预估'};
 for(const [ledgerOA,manualOA,matched] of [['OA001','OA002',false],['错误编号甲','错误编号乙',false],['OA001','错误编号',false],['','OA001',true],['OA001','未提交OA',true],['错误编号甲','错误编号甲',true]]){
  const result=build(inputs([],[row({...base,oa:ledgerOA,notes:''})],[],[row({...base,oa:manualOA})]));
  assert.equal(roleRows(result,'manualBudget').length,matched?0:1,`${ledgerOA} / ${manualOA}`);
 }
});
test('备注预估匹配须双向唯一，不用一条台账覆盖多条手工或任选台账候选',()=>{
 const ledger=row({oa:'',category:'正常付款-正常对账表'}),manual=row({oa:'',category:'正常付款-正常对账表',notes:'此款为预估'});
 for(const [ledgers,manuals] of [[[ledger,ledger],[manual]],[[ledger],[manual,manual]],[[ledger,ledger],[manual,manual]]]){
  const result=build(inputs([],ledgers,[],manuals));assert.equal(roleRows(result,'manualBudget').length,manuals.length);assert.equal(result.canExport,false);assert(result.issues.some(i=>i.type==='duplicate'&&!i.blocking));assert(result.issues.some(i=>i.type==='comparison'&&i.blocking&&!i.resolved));
 }
 const withOrdinary=build(inputs([],[ledger],[],[ledger,manual]));assert.equal(roleRows(withOrdinary,'manualBudget').length,1,'普通对比记录已占同一台账，不能再覆盖备注预估');assert.equal(withOrdinary.canExport,true,'两笔已分别与手工一致，不因重复参考提示阻止');assert.equal(withOrdinary.summary.totals.totalCents,20000);assert.equal(withOrdinary.comparison.totals.manualCents,20000);
});
test('备注预估不覆盖手工选择、理由、付款关联和台账剔除，明确保留台账仍可恢复分类',()=>{
 const ledger=row({oa:'',category:'正常付款-正常对账表'}),manual=row({oa:'',category:'正常付款-正常对账表',notes:'此款为预估'}),i=inputs([],[ledger],[],[manual]);
 const Import=require('../quarter-budget-import.js'),ledgerId=Import.parse(i.ledger,'ledger').records[0].id,manualId=Import.parse(i.manualBudget,'manualBudget').records[0].id;
 for(const selected of [{excluded:'否',reason:'已确认保留手工'},{excluded:'是',reason:'人工剔除手工'},{reason:'尚待复核的人工说明'}]){
  const decisions={[manualId]:selected},before=JSON.stringify(decisions),result=build(i,{decisions});
  assert.equal(roleRows(result,'manualBudget').length,1);assert.equal(roleRows(result,'manualBudget')[0].category,'正常付款-预估付款');assert.equal(JSON.stringify(decisions),before);
 }
 const matches={[manualId]:'selected-payment-proof'},before=JSON.stringify(matches),linked=build(i,{matches});assert.equal(roleRows(linked,'manualBudget').length,1);assert.equal(JSON.stringify(matches),before);
 const replace=build(i,{decisions:{[ledgerId]:{excluded:'是',reason:'保留手工版本'},[manualId]:{excluded:'否',reason:'人工已确认'}}});
 assert.equal(roleRows(replace,'manualBudget').length,1);assert.equal(replace.summary.totals.totalCents,10000);assert.equal(replace.canExport,true);assert.match(roleRows(replace,'manualBudget')[0].notes,/人工已确认/);
 const excluded=build(i,{decisions:{[ledgerId]:{excluded:'是',reason:'台账暂不纳入'}}});assert.equal(roleRows(excluded,'manualBudget').length,1);
 const sourceExcluded=build(inputs([],[row({oa:'',category:'正常付款-正常对账表',excluded:'是'})],[],[manual]));assert.equal(roleRows(sourceExcluded,'manualBudget').length,1);
 const manualExcluded=build(inputs([],[ledger],[],[row({oa:'',category:'正常付款-正常对账表',notes:'此款为预估',excluded:'是'})]));assert.equal(roleRows(manualExcluded,'manualBudget').length,1);assert.equal(roleRows(manualExcluded,'manualBudget')[0].category,'正常付款-预估付款');assert.equal(roleRows(manualExcluded,'manualBudget')[0].excluded,'是');
 const keepLedger=build(i,{decisions:{[ledgerId]:{excluded:'否',reason:'台账已确认'}}});assert.equal(roleRows(keepLedger,'manualBudget').length,0);assert.equal(keepLedger.comparison.totals.differenceCents,0);
 const duplicateManual=inputs([],[ledger],[],[manual,manual]);const result=build(duplicateManual,{decisions:{[manualId]:{excluded:'是',reason:'已有人工选择'}}});assert.equal(roleRows(result,'manualBudget').length,2,'人工选择另一行也不能使台账被重复覆盖');
});
test('不同已知月份的无OA同额款不产生重复确认；零金额仍正常显示',()=>{
 const result=build(inputs([],[],[row({oa:'',amount:0})],[row({oa:'',amount:0,month:serial('2027-01-01'),category:'正常付款-预估付款'})]));
 assert.equal(result.records.length,2);assert.equal(result.canExport,false,'起月仅系统有零金额仍需确认，跨月重复不阻止');assert.equal(result.pendingComparisonCount,1);assert(!result.issues.some(i=>i.type==='duplicate'));assert.equal(result.summary.totals.totalCents,0);
});
test('空金额、错误缓存不按0统计，可明确剔除并说明原因；金额issue不重复',()=>{
 for(const cell of [{t:'s',v:''},{t:'n',f:'SUM(Z1:Z2)'},{t:'e',v:15,w:'#VALUE!'}]){
  const i=inputs([],[],[row({amount:10})]);i.budget.book.Sheets.预估预算.F2=cell;
  let result=build(i);const r=result.records[0];assert.equal(result.canExport,false);assert.equal(result.summary.totals.totalCents,null);assert.equal(blocking(result).filter(i=>i.type==='amount').length,1);assert.equal(blocking(result).filter(i=>i.type==='error').length,0);assert.match(blocking(result)[0].message,/F2/);
  result=build(i,{decisions:{[r.id]:{excluded:'是'}}});assert.equal(result.canExport,false);
  result=build(i,{decisions:{[r.id]:{excluded:'是',reason:'源金额待补，本次暂不纳入'}}});assert.equal(result.canExport,true);assert.equal(result.summary.totals.totalCents,0);
 }
});
test('同月同笔手工付款时间留空、跟单员不同也能与付款节奏唯一配对',()=>{
 const payment={month:serial('2027-01-25'),amount:716337,category:'正常付款-谈判付款表'};
 const i=inputs([row(payment)],[],[],[]);
 i.manualBudget.book.Sheets.Sheet1=X.utils.aoa_to_sheet([[...H,'付款时间'],[...row({...payment,owner:'另一人',month:serial('2027-01-01')}),'']]);
 const data=build(i,{budgetStartMonth:'2027-01'}),c=data.comparison;
 assert.equal(c.rows.length,1);assert.equal(c.rows[0].status,'一致');assert.equal(c.rows[0].paymentTime,'2027-01-25');
 assert.equal(data.manualRecords[0].paymentTime,'');assert.deepEqual(c.totals,{systemCents:71633700,manualCents:71633700,differenceCents:0});
});
test('预估表只写月份，唯一同笔手工预估保留对比来源和日期，不重复加到系统',()=>{
 const common={category:'正常付款-预估付款',amount:52500,summary:'70%尾款',oa:''};
 const b=row({...common,month:'12月'}),m=row({...common,month:'2026-12-25',notes:'手工补充'});
 const i=inputs([],[],[b],[m]),r=build(i),c=r.comparison.rows;
 assert.equal(c.length,1);assert.equal(c[0].status,'一致');assert.equal(c[0].systemSources[0].role,'budget');
 assert.equal(c[0].manualSources[0].role,'manualBudget');assert.equal(r.summary.totals.totalCents,5250000);
 assert.equal(c[0].paymentTime,'2026-12-25');assert.match(r.records[0].notes,/手工补充/);
 const id=r.records[0].id,edited=build(i,{decisions:{[id]:{estimatedPaymentDate:'2026-12-20'}}});
 assert.equal(edited.records[0].paymentTime,'2026-12-20');assert.equal(edited.records.length,1);
 const deleted=build(i,{decisions:{[id]:{excluded:'是',reason:'本期不计'}}});
 assert.equal(deleted.summary.totals.totalCents,0);assert.equal(deleted.comparison.totals.manualCents,5250000);
 for(const patch of [{subject:'主体二'},{summary:'不同表述'},{oa:'OA2'}]){
  const paired=build(inputs([],[],[b],[row({...common,...patch})]));
  assert.equal(paired.records.length,1);assert.equal(paired.comparison.rows[0].status,'一致');
  assert(!C.isAccuratePaymentDate(paired.records[0].paymentTime),'放宽比对不扩大自动补具体日期的范围');
 }
 for(const patch of [{amount:52501},{amount:'$52500.00'},{month:'2027-01-01'}]){
  const different=build(inputs([],[],[b],[row({...common,...patch})]));
  assert.equal(different.records.length,2,JSON.stringify(patch));
 }
 for(const [budget,manual] of [[[b,b],[m]],[[b],[m,m]]])assert.equal(build(inputs([],[],budget,manual)).records.length,3);
});
test('同 OA 同额跨币种不去重、不借用已付依据，合计分币种计算',()=>{
 const r=build(inputs([row({amount:'$100',status:'已支付'})],[row({amount:100})]));
 assert.equal(r.records.length,2);assert.equal(r.deleted.length,0);
 assert.equal(r.records[1].status,'待核对');assert.equal(C.duplicateReviewGroups(r).length,0);
 assert.equal(r.summary.totals.totalCents,10000);assert.equal(r.summary.totals.paidCents,0);
 assert.equal(r.summary.usdTotals.paidCents,10000);assert.equal(r.summary.monthly.length,2);
});
test('手工对比基准缺金额保持null且阻止下载，系统侧剔除不能修改手工基准',()=>{
 const i=inputs([],[],[],[row({amount:null,category:'正常付款-预估付款'})]);let result=build(i),r=result.records[0];
 assert.equal(result.comparison.totals.manualCents,null);assert.equal(result.comparison.rows[0].differenceCents,null);assert.equal(result.comparison.rows[0].status,'金额待核对');assert.equal(result.canExport,false);
 result=build(i,{decisions:{[r.id]:{excluded:'是',reason:'暂不计入系统预算'}}});assert.equal(result.comparison.totals.systemCents,0);assert.equal(result.comparison.totals.manualCents,null);assert.equal(result.canExport,false);
});
test('逐笔对比不把0.1和0.2合成0.3，无法唯一对应时保留单侧且总额不变',()=>{
 const n=[row({supplier:'甲',amount:0.1,category:'正常付款-谈判付款表'}),row({supplier:'甲',amount:0.2,category:'正常付款-谈判付款表'})];
 const l=[row({supplier:'乙',amount:20,category:'正常付款-正常对账表'})];
 const m=[row({supplier:'甲',amount:0.3,category:'正常付款-谈判付款表'}),row({supplier:'丙',amount:5,category:'谈判付款-谈判付款表'})];
 const result=build(inputs(n,l,[],m)),comparison=result.comparison;
 assert.equal(comparison.rows.length,5);assert.deepEqual(comparison.totals,{systemCents:2030,manualCents:530,differenceCents:1500});
 const a=comparison.rows.filter(r=>r.supplier==='甲'),b=comparison.rows.find(r=>r.supplier==='乙'),c=comparison.rows.find(r=>r.supplier==='丙');
 assert.deepEqual(a.map(r=>[r.systemCents,r.manualCents,r.differenceCents,r.status]),[[10,0,10,'仅系统有'],[20,0,20,'仅系统有'],[0,30,-30,'仅手工有']]);
 assert.deepEqual([b.systemCents,b.manualCents,b.status],[2000,0,'仅系统有']);assert.deepEqual([c.systemCents,c.manualCents,c.status],[0,500,'仅手工有']);
});
test('同供应商591517.5货款和15000售后费用独立核对，双侧每笔来源和备注不聚合',()=>{
 const common={supplier:'同一供应商',oa:'',category:'正常付款-正常对账表'};
 const l=[row({...common,amount:591517.5,summary:'货款',notes:'货款原备注'}),row({...common,amount:15000,summary:'售后费用',notes:'售后原备注'})];
 const m=[row({...common,amount:15000,summary:'售后费用'}),row({...common,amount:591517.5,summary:'货款'})],i=inputs([],l,[],m),before=JSON.stringify(i),result=build(i),c=result.comparison;
 assert.equal(c.rows.length,2);assert.deepEqual(c.rows.map(r=>[r.systemCents,r.manualCents,r.status]),[[59151750,59151750,'一致'],[1500000,1500000,'一致']]);assert.deepEqual(c.totals,{systemCents:60651750,manualCents:60651750,differenceCents:0});
 assert.deepEqual(c.rows.map(r=>r.manualSources[0].row),[3,2]);assert(c.rows.every(r=>r.systemSources.length===1&&r.manualSources.length===1));assert.equal(new Set(c.rows.map(r=>r.id)).size,2);
 assert.deepEqual(c.rows.map(r=>r.systemRecordId),result.records.map(r=>r.id));assert.equal(new Set(c.rows.map(r=>r.manualRecordId)).size,2);assert.equal(c.rows[0].amount,591517.5);assert.equal(c.rows[1].cents,1500000);assert.equal(c.rows[1].summary,'售后费用');assert.match(c.rows[1].notes,/售后原备注/);assert.doesNotMatch(c.rows[1].notes,/货款原备注/);
 assert.deepEqual(build(i).comparison,c);assert.equal(JSON.stringify(i),before);
});
test('逐笔先匹配同金额，剩余仅明确相同OA或摘要且双向唯一时显示金额差异',()=>{
 const common={oa:'',category:'正常付款-正常对账表'},l=[row({...common,amount:100}),row({...common,amount:200})],m=[row({...common,amount:210}),row({...common,amount:100})];
 const c=build(inputs([],l,[],m)).comparison;assert.equal(c.rows.length,2);assert.deepEqual(c.rows.map(r=>[r.systemCents,r.manualCents,r.differenceCents,r.status]),[[20000,21000,-1000,'金额差异'],[10000,10000,0,'一致']]);
 const oa=build(inputs([],[row({...common,oa:'OA001',summary:'',amount:100})],[],[row({...common,oa:'OA001',summary:'',amount:105})])).comparison;assert.equal(oa.rows.length,1);assert.equal(oa.rows[0].differenceCents,-500);
 const weak=build(inputs([],[row({...common,summary:'',amount:100})],[],[row({...common,summary:'',amount:105})])).comparison;assert.equal(weak.rows.length,2);assert(weak.rows.every(r=>!r.systemRecordId||!r.manualRecordId));
});
test('同额多期无法唯一对应保持单侧，不按顺序任选；明确不同摘要可各自对应',()=>{
 const common={oa:'',category:'正常付款-正常对账表'},same=row(common),c=build(inputs([],[same,same],[],[same,same])).comparison;
 assert.equal(c.rows.length,4);assert.equal(c.rows.filter(r=>r.status==='仅系统有').length,2);assert.equal(c.rows.filter(r=>r.status==='仅手工有').length,2);assert.deepEqual(c.totals,{systemCents:20000,manualCents:20000,differenceCents:0});assert.equal(new Set(c.rows.map(r=>r.id)).size,4);
 const first=row({...common,summary:'第一期'}),second=row({...common,summary:'第二期'}),unique=build(inputs([],[first,second],[],[second,first])).comparison;
 assert.equal(unique.rows.length,2);assert(unique.rows.every(r=>r.status==='一致'));assert.deepEqual(unique.rows.map(r=>r.manualSources[0].row),[3,2]);
});
test('同供应商同原币金额双向唯一时允许单边无 OA，双方有 OA 必须相同',()=>{
 const common={category:'正常付款-正常对账表',oa:'OA001'};
 for(const change of [{supplier:'另一供应商'},{oa:'OA002'},{oa:'原始错误编号'}]){
  const c=build(inputs([],[row(common)],[],[row({...common,...change})])).comparison;assert.equal(c.rows.length,2,JSON.stringify(change));assert(c.rows.every(r=>!r.systemRecordId||!r.manualRecordId));
 }
 const unknown=row({...common,supplier:'多家供应商'});
 assert.equal(build(inputs([],[unknown],[],[unknown])).comparison.rows.length,2);
 for(const [left,right] of [['OA001','oa001'],['OA001',''],['未提交OA','OA001'],['/','OA001'],['','']]){
  const c=build(inputs([],[row({...common,oa:left})],[],[row({...common,oa:right,category:'正常付款-谈判付款表',summary:'手工摘要',subject:'另一主体'})])).comparison;
  assert.equal(c.rows.length,1);assert.equal(c.rows[0].status,'一致');assert.equal(c.rows[0].category,common.category);
  assert.equal(c.rows[0].subject,'合成主体');assert.equal(c.rows[0].oa,left);assert.match(c.rows[0].comparisonNote,/系统分类/);
 }
 const a=row({...common,oa:'OA001'}),b=row({...common,oa:'OA002'}),none=row({...common,oa:''});
 for(const [system,manual] of [[[a,b],[none]],[[none],[a,b]]]){
  const c=build(inputs([],system,[],manual)).comparison;
  assert.equal(c.rows.length,3);assert(c.rows.every(r=>r.status!=='一致'));
 }
 for(const [system,manual] of [[[a,a,none],[a]],[[a],[a,a,none]]]){
  const c=build(inputs([],system,[],manual)).comparison;
  assert.equal(c.rows.length,4);assert(!c.rows.some(r=>r.status==='一致'),'未唯一确定的相同 OA 不能被空号行占用');
 }
 const reserved=build(inputs([],[a,b],[],[none,a])).comparison;
 assert.deepEqual(reserved.rows.map(r=>[r.oa,r.manualSources[0].row]),[['OA001',3],['OA002',2]]);
});
test('唯一手工月份同步到系统汇总，不补具体日期或付款状态，人工跨月调整优先',()=>{
 const base={oa:'',supplier:'美元供应商',subject:'VOCIC',amount:'$107,748.07',category:'正常付款-正常对账表'};
 const ledger=row({...base,month:null,summary:'70%尾款'}),manual=row({...base,month:serial('2026-12-26'),summary:'',status:'已支付'});
 const i=inputs([],[ledger],[],[manual]),before=JSON.stringify(i),d=build(i),r=d.records[0];
 assert.equal(r.monthKey,'2026-12');assert.equal(r.originalMonthKey,'');assert.equal(r.paymentTime,'');assert.equal(r.status,'待核对');
 assert.match(r.notes,/按手工预算归入2026年12月.*Sheet1/);assert.equal(d.summary.monthly[0].monthKey,'2026-12');
 assert.deepEqual(d.comparison.rows.map(v=>[v.status,v.systemCents,v.manualCents,v.currency]),[['一致',10774807,10774807,'USD']]);
 assert.deepEqual(blocking(d).map(i=>i.type),['paymentDate']);assert(!d.warnings.some(w=>w.includes('计入“月份待核对”')));
 const moved=build(i,{decisions:{[r.id]:{estimatedPaymentDate:'2027-01-10'}}});
 assert.equal(moved.records[0].monthKey,'2027-01');assert.equal(moved.comparison.rows[0].status,'仅手工有');assert.equal(JSON.stringify(i),before);
 for(const change of [{amount:107748.07},{amount:'$107748.08'},{month:null},{supplier:'其他'}]){
  const unpaired=build(inputs([],[ledger],[],[row({...base,...change})]));
  assert.equal(unpaired.records[0].monthKey,'',JSON.stringify(change));
 }
 const unresolved=build(inputs([],[ledger],[],[manual,row({...base,month:'2027-01'})]));
 assert.equal(unresolved.records[0].monthKey,'','跨月多笔候选不任选');
 const many=build(inputs([],[ledger,ledger],[],[manual]));
 assert(many.records.every(r=>!r.monthKey));assert.equal(many.comparison.rows[0].status,'仅手工有');
});
test('主体待核对时按供应商及同月金额唯一配对，系统主体、日期与来源不变',()=>{
 const common={subject:'待核对',oa:'未提交OA',summary:'待核对',category:'正常付款-谈判付款表',month:serial('2026-12-25'),amount:311234};
 for(const amount of [311234,0,-5]){
  const r=row({...common,amount}),i=inputs([r],[],[],[r]),before=JSON.stringify(i),result=build(i),c=result.comparison;
  assert.equal(c.rows.length,1);assert.deepEqual([c.rows[0].systemCents,c.rows[0].manualCents,c.rows[0].differenceCents,c.rows[0].status],[amount*100,amount*100,0,'一致']);assert.equal(result.records.length,1);assert.equal(result.summary.totals.totalCents,amount*100);assert.equal(result.records[0].subject,'待核对');assert.equal(result.manualRecords[0].subject,'待核对');assert.equal(result.records[0].status,'待核对');assert.equal(c.rows[0].systemSources[0].role,'negotiated');assert.equal(c.rows[0].manualSources[0].role,'manualBudget');assert.equal(JSON.stringify(i),before);
 }
 for(const change of [{subject:'迈德斯特'},{subject:'待确认'},{month:serial('2026-12-24')},{month:'2026-12'},{category:'正常付款-正常对账表'},{oa:'OA002'},{summary:'不同摘要'}]){
  const c=build(inputs([row(common)],[],[],[row({...common,...change})])).comparison;
  assert.equal(c.rows.length,1);assert.equal(c.rows[0].status,'一致');assert.equal(c.rows[0].subject,'待核对');
 }
 for(const change of [{supplier:'另一供应商'},{amount:311235},{amount:null}]){
  const c=build(inputs([row(common)],[],[],[row({...common,...change})])).comparison;assert.equal(c.rows.length,2,JSON.stringify(change));assert(c.rows.every(r=>!r.systemRecordId||!r.manualRecordId));
 }
 for(const count of [[2,1],[1,2],[2,2]]){
  const r=row(common),result=build(inputs(Array(count[0]).fill(r),[],[],Array(count[1]).fill(r)));assert.equal(result.comparison.rows.length,count[0]+count[1]);assert(result.comparison.rows.every(r=>!r.systemRecordId||!r.manualRecordId));
 }
 for(const change of [{subject:''},{month:'2026-12'},{category:' '},{category:'待核对'}]){
  const r=row({...common,...change});assert.equal(build(inputs([r],[],[],[r])).comparison.rows[0].status,'一致');
 }
 for(const change of [{supplier:'多家供应商'},{amount:null}]){
  const r=row({...common,...change}),result=build(inputs([r],[],[],[r]));assert.equal(result.comparison.rows.length,2,JSON.stringify(change));
 }
});
test('手工预估自加入系统先按原记录对应，重复同额也不占用其他手工记录',()=>{
 const r=row({supplier:'多家供应商',oa:'',summary:'',category:'正常付款-预估付款'}),i=inputs([],[],[r],[r,r]),before=JSON.stringify(i),result=build(i),c=result.comparison;
 assert.equal(c.rows.length,3);const self=c.rows.filter(r=>r.systemRecordId&&r.manualRecordId);assert.equal(self.length,2);assert(self.every(r=>r.systemRecordId===r.manualRecordId&&r.status==='一致'));assert.equal(c.rows.filter(r=>r.status==='仅系统有').length,1);assert.equal(JSON.stringify(i),before);
});
test('逐笔保留零值负值与空金额门禁，人工剔除后的手工单侧保留完整展示字段',()=>{
 const common={oa:'',category:'正常付款-正常对账表'},l=[row({...common,amount:0,summary:'零金额'}),row({...common,amount:-5,summary:'冲减款'}),row({...common,amount:100,summary:'未补金额'})],m=[row({...common,amount:0,summary:'零金额'}),row({...common,amount:-5,summary:'冲减款'}),row({...common,amount:null,summary:'未补金额'})];
 const incomplete=build(inputs([],l,[],m));assert.equal(incomplete.comparison.rows.length,3);assert.equal(incomplete.canExport,false);assert.equal(incomplete.comparison.totals.manualCents,null);assert.equal(incomplete.comparison.rows[0].status,'金额待核对');assert.equal(incomplete.comparison.rows[0].differenceCents,null);assert.deepEqual(incomplete.comparison.rows.slice(1).map(r=>r.systemCents),[0,-500]);
 const i=inputs([],[row(common)],[],[row({...common,owner:'手工跟单员',oa:'MANUAL001',summary:'手工原摘要',notes:'原手工备注'})]),id=build(i).records[0].id,only=build(i,{decisions:{[id]:{excluded:'是',reason:'不纳入'}}}).comparison.rows[0];
 assert.equal(only.systemRecordId,'');assert.notEqual(only.manualRecordId,'');assert.deepEqual([only.systemCents,only.manualCents,only.status],[0,10000,'仅手工有']);assert.deepEqual([only.summary,only.owner,only.oa,only.amount,only.notes],['手工原摘要','手工跟单员','MANUAL001',100,'原手工备注']);assert.equal(only.systemSources.length,0);assert.equal(only.manualSources.length,1);
});
test('付款时间展示保留实际日期及手工单侧日期，不改变月份对应、金额或11列导出行',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({category,month:serial('2026-12-10')})],[],[row({category,month:serial('2026-12-18')})]),before=JSON.stringify(i),result=build(i);
 assert.equal(result.records[0].paymentTime,'2026-12-10');assert.equal(result.manualRecords[0].paymentTime,'2026-12-18');assert.equal(result.records[0].month,serial('2026-12-10'));assert.equal(result.records[0].monthKey,'2026-12');assert.equal(result.comparison.rows.length,1);assert.equal(result.comparison.rows[0].paymentTime,'2026-12-10');assert.equal(result.comparison.rows[0].status,'一致');assert.equal(C.toRow(result.records[0]).length,11);assert.equal(JSON.stringify(i),before);
 const manualOnly=inputs([],[],[],[row({category,month:serial('2026-12-18')})]),initial=build(manualOnly),id=initial.manualRecords[0].id;assert.equal(initial.comparison.rows[0].paymentTime,'2026-12-18');const kept=build(manualOnly,{decisions:{[id]:{excluded:'否'}}});assert.equal(kept.records[0].paymentTime,'2026-12-18');assert.equal(kept.comparison.rows[0].paymentTime,'2026-12-18');
 const n=schedule([['合成供应商','合成主体','MDST-DGFK20261110001','12月10日-100',100,null,'合成货款']]),legacy=build({...inputs(),negotiated:n}).records[0];assert.equal(legacy.paymentTime,'2026-12-10');assert.equal(legacy.month,serial('2026-12-01'));assert.equal(C.toRow(legacy)[0],serial('2026-12-01'));
});
test('同笔跨分类采用系统分类，手工其他月份及未知月份提示且不混入本月',()=>{
 const result=build(inputs([row({subject:'浙江迈德斯特医疗器械科技有限公司',category:'正常付款-谈判付款表'})],[],[],[
  row({subject:'迈德斯特',category:'正常付款-正常对账表'}),row({month:serial('2027-01-01'),category:'正常付款-正常对账表'}),row({month:null,category:'正常付款-正常对账表'})
 ]));
 assert.equal(result.comparison.rows.length,1);assert.equal(result.comparison.rows[0].category,'正常付款-谈判付款表');assert.equal(result.comparison.totals.manualCents,10000);assert.equal(result.comparison.warnings.length,2);assert(result.comparison.rows.every(r=>r.subject==='迈德斯特'));
});
test('仅月份按预算起月顺延，明确年份不变，空月份仍计入单列而不当零',()=>{
 const result=build(inputs([],[],[row({month:'1月',oa:'A001'}),row({month:'2026.4月',oa:'A002'}),row({month:null,oa:'A003'})]));
 assert.deepEqual(result.records.map(r=>r.monthKey),['2027-01','2026-04','']);assert.equal(result.summary.totals.totalCents,30000);assert(result.summary.monthly.some(r=>r.monthKey===''&&r.totalCents===10000));assert.equal(result.canExport,false);assert.equal(blocking(result).filter(i=>i.type==='paymentDate').length,3);
});
test('人工剔除同步影响系统对比，手工原金额与备注保持不变',()=>{
 const i=inputs([row({category:'谈判付款-谈判付款表'})],[],[],[row({category:'谈判付款-谈判付款表',notes:'原手工备注'})]);const first=build(i),id=first.records[0].id;
 const result=build(i,{decisions:{[id]:{excluded:'是',reason:'不再支付'}}});assert.equal(result.comparison.totals.systemCents,0);assert.equal(result.comparison.totals.manualCents,10000);assert.equal(result.comparison.totals.differenceCents,-10000);assert.equal(i.manualBudget.book.Sheets.Sheet1.H2.v,'原手工备注');
});
test('同原表相同OA同月同额各分期按自己的金额格状态保留',()=>{
 const n=schedule([['合成供应商','合成主体','MDST-DGFK20261110001','12月10日-100；12月25日-100',100,100,'合成货款']]);n.book.Sheets.谈判付款.E2.s={fill:{patternType:'solid',fgColor:{rgb:'FFFF0000'}}};
 const result=build({...inputs(),negotiated:n});assert.deepEqual(result.records.map(r=>r.status),['已支付','未支付']);assert.equal(result.summary.totals.paidCents,10000);
});
test('同一已付依据不能同时支付两条没有独立依据的记录',()=>{
 const result=build(inputs([],[row({oa:'',status:'已支付'})],[row({oa:''}),row({oa:''})]));
 assert.deepEqual(roleRows(result,'budget').map(r=>r.status),['待核对','待核对']);assert.equal(result.summary.totals.paidCents,10000);
});
test('无月份的台账汇总不能作为同一排期之外的第二份付款证据',()=>{
 const n=schedule([['合成供应商','合成主体','MDST-DGFK20261110001','12月10日-100',100,null,'合成货款']]);n.book.Sheets.谈判付款.E2.s={fill:{patternType:'solid',fgColor:{rgb:'FFFF0000'}}};
 const result=build({...inputs([],[row({month:null,status:'已支付'})]),negotiated:n});assert.equal(result.records.length,2);assert.equal(result.summary.totals.paidCents,0);assert(result.records.every(r=>r.status==='待核对'));
});
test('弱待核对状态不能覆盖本行明确已支付，手工对比的已付也不是状态依据',()=>{
 let result=build(inputs([row({status:'已支付'})],[row()]));assert.equal(result.records[0].status,'已支付');
 result=build(inputs([row()],[],[],[row({status:'已支付',category:'谈判付款-谈判付款表'})]));assert.equal(result.records[0].status,'待核对');assert.equal(result.summary.totals.paidCents,0);
});
test('台账明确已付与同月未付排期冲突仍待核对',()=>{
 const n=schedule([['合成供应商','合成主体','MDST-DGFK20261110001','12月10日-100',100,null,'合成货款']]);
 const result=build({...inputs([],[row({status:'已支付'})]),negotiated:n});assert.equal(result.records[0].status,'待核对');assert.match(result.records[0].notes,/台账.*冲突/);
});
test('失效付款依据选择提示且不能沿用旧选择',()=>{
 const i=inputs([row()]),r=build(i).records[0];const result=build(i,{matches:{[r.id]:'stale-id'}});assert.equal(result.records[0].status,'待核对');assert(result.warnings.some(w=>w.includes('失效')));
});
test('合并金额包含已付及未付部分时不能认定整笔已付',()=>{
 const result=build(inputs([],[row({amount:100,status:'已支付'}),row({amount:200,status:'未支付'})],[row({oa:'',amount:300,notes:'100.00+200.00',status:'未支付'})]));
 const combined=roleRows(result,'budget')[0];assert.equal(combined.status,'待核对');assert.match(combined.notes,/合并金额/);
});
test('其他月份已付分期不会支付本月同额记录，有无OA均适用',()=>{
 for(const oa of ['MDST-DGFK20261110001','']){
  const result=build(inputs([row({oa,status:'已支付'})],[],[row({oa,month:serial('2027-01-01')})]));const target=roleRows(result,'budget')[0];assert.equal(target.status,'待核对');assert.match(target.notes,/月份不同/);
 }
});
test('明确不同摘要的同OA同额分期不能借用其他分期已付状态',()=>{
 const n=schedule([['合成供应商','合成主体','MDST-DGFK20261110001','12月10日-100',100,null,'第一笔']]);
 const result=build({...inputs([],[row({summary:'第二笔',status:'已支付'})]),negotiated:n});assert.equal(result.records.length,2);assert.deepEqual(result.records.map(r=>r.status),['未支付','已支付']);assert.equal(result.summary.totals.paidCents,10000);
});
test('明确单笔状态不按网页行序交换，重复同额各有独立依据',()=>{
 const result=build(inputs([row({summary:'第二笔',status:'未支付'}),row({summary:'第一笔',status:'已支付'})]));
 assert.deepEqual(result.records.map(r=>[r.summary,r.status]),[['第二笔','未支付'],['第一笔','已支付']]);
});
test('来源追加不覆盖原备注，重复计算不累积备注',()=>{
 const i=inputs([row({notes:'保留原说明\n分期付款条件'})]);const a=build(i),b=build(i);assert.equal(a.records[0].notes,b.records[0].notes);assert.match(a.records[0].notes,/^保留原说明\n分期付款条件\n来源：/);assert.equal(i.negotiated.book.Sheets[names.negotiated].H2.v,'保留原说明\n分期付款条件');
});
test('汇总及对比不会静默超出安全整数分，空结果为明确零',()=>{
 assert.throws(()=>C.summarize([{monthKey:'2026-12',category:'测试',cents:Number.MAX_SAFE_INTEGER,status:'未支付'},{monthKey:'2026-12',category:'测试',cents:1,status:'未支付'}]),/范围/);
 const result=build(inputs([],[],[],[]));assert.deepEqual(result.comparison.totals,{systemCents:0,manualCents:0,differenceCents:0});assert.equal(result.canExport,true);
});
test('页面分组与预算对比共用年月、供应商、主体及分类归一化口径',()=>{
 const record={monthKey:'2026-12',supplier:' 合成 供应商 ',subject:'浙江迈德斯特医疗器械科技有限公司',category:'正常付款-预估付款'};
 const group={...record,supplier:'合成供应商',subject:'迈德斯特'};
 assert.equal(C.comparisonKey(record),C.comparisonKey(group));
 for(const changed of [{monthKey:'2027-01'},{supplier:'另一供应商'},{subject:'国源'},{category:'谈判付款-谈判付款表'}])assert.notEqual(C.comparisonKey(record),C.comparisonKey({...group,...changed}));
});

test('同金额两来源一行确认合并，只计选择来源一次且保留原记录与备注',()=>{
 const i=inputs([],[],[row({oa:'',notes:'原预估备注'})],[row({oa:'',category:'正常付款-预估付款',notes:'手工原备注'})]),result=previouslyReviewed(i),before=JSON.stringify(result);
 const groups=C.duplicateReviewGroups(result);assert.equal(groups.length,1);assert.equal(groups[0].records.length,2);assert.equal(groups[0].canMerge,true);assert.equal(groups[0].cents,10000);
 const keep=groups[0].records[1],decisions=C.applyDuplicateReviewDecision(result,{},groups[0].id,'keep:'+keep.id),next=build(i,{decisions});
 assert.deepEqual(C.applyDuplicateReviewDecision(result,decisions,groups[0].id,'keep:'+keep.id),decisions);
 assert.equal(next.canExport,true);assert.equal(next.summary.totals.totalCents,10000);assert.equal(next.records.filter(r=>r.excluded!=='是')[0].id,keep.id);assert.equal(next.records.length,2);
 assert.match(decisions[groups[0].records[0].id].reason,/manualBudget.xlsx.*Sheet1.*第2行/);assert.match(next.records[1].notes,/手工原备注/);assert.match(next.records[0].notes,/原预估备注/);assert.equal(JSON.stringify(result),before);
});
test('同金额三来源跨分类也一行，可任选一个来源保留',()=>{
 const i=inputs([],[row({oa:'',category:'正常付款-正常对账表'})],[row({oa:'',category:'正常付款-预估付款'})],[row({oa:'',category:'正常付款-预估付款'})]),result=build(i),group=C.duplicateReviewGroups(result)[0];
 assert.equal(C.duplicateReviewGroups(result).length,1);assert.equal(group.records.length,3);assert.equal(group.canMerge,true);
 for(const kept of group.records){
  const decisions=C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+kept.id),next=build(i,{decisions});
  assert.equal(next.canExport,true);assert.equal(next.summary.totals.totalCents,10000);assert.equal(next.records.filter(r=>r.excluded!=='是')[0].id,kept.id);
 }
});
test('不合并全部保留，已有原因保留且重复选择不累积确认文本；重置不影响其他组',()=>{
 const i=inputs([],[],[row({oa:''})],[row({oa:'',category:'正常付款-预估付款'})]),result=previouslyReviewed(i),group=C.duplicateReviewGroups(result)[0];
 const old={other:{excluded:'否',reason:'其他组原选择'},[group.records[0].id]:{excluded:'否',reason:' 已经人工写下的原因 '}};
 const oldSnapshot=JSON.stringify(old),next=C.applyDuplicateReviewDecision(result,old,group.id,'separate');
 assert.equal(JSON.stringify(old),oldSnapshot);assert.notEqual(next,old);assert.notEqual(next.other,old.other);assert.deepEqual(next.other,old.other);
 assert.equal(next[group.records[0].id].reason,' 已经人工写下的原因 \n人工确认不同款项，分别保留');assert(group.records.every(r=>next[r.id].excluded==='否'));
 assert.deepEqual(C.applyDuplicateReviewDecision(result,next,group.id,'separate'),next);assert.equal(build(i,{decisions:next}).summary.totals.totalCents,20000);assert.equal(build(i,{decisions:next}).canExport,true);
 const reset=C.applyDuplicateReviewDecision(result,next,group.id,'');assert.deepEqual(reset,{other:old.other});assert.equal(build(i,{decisions:reset}).canExport,true);
});
test('改选合并来源或不合并只替换本组自动标记，保留人工说明和其他组内容',()=>{
 const result=previouslyReviewed(inputs([],[],[row({oa:''})],[row({oa:'',category:'正常付款-预估付款'})])),group=C.duplicateReviewGroups(result)[0],[a,b]=group.records,foreign='人工确认同笔款项，仅保留：其他来源.xlsx / 其他表 第99行',manual=' 人工说明前后空格保留 \n补充：请复核附件\n'+foreign,old={other:{excluded:'是',reason:'其他组原说明'},[a.id]:{excluded:'否',reason:manual}},snapshot=JSON.stringify(old);
 const first=C.applyDuplicateReviewDecision(result,old,group.id,'keep:'+a.id),firstNote=first[b.id].reason,next=C.applyDuplicateReviewDecision(result,first,group.id,'keep:'+b.id),nextNote=next[b.id].reason;
 assert.notEqual(firstNote,nextNote);assert.equal(next[a.id].reason,manual+'\n'+nextNote);assert(!next[a.id].reason.split('\n').includes(firstNote));assert.equal(next[a.id].excluded,'是');assert.equal(next[b.id].excluded,'否');assert.deepEqual(next.other,old.other);assert.equal(JSON.stringify(old),snapshot);
 const separated=C.applyDuplicateReviewDecision(result,next,group.id,'separate');assert.equal(separated[a.id].reason,manual+'\n人工确认不同款项，分别保留');assert.equal(separated[b.id].reason,'人工确认不同款项，分别保留');assert.deepEqual(C.applyDuplicateReviewDecision(result,separated,group.id,'separate'),separated);
 const restored=C.applyDuplicateReviewDecision(result,separated,group.id,'keep:'+a.id);assert.equal(restored[a.id].reason,manual+'\n'+firstNote);assert.equal(restored[b.id].reason,firstNote);
});
test('明确合并共享校验仅返回完整有效确认的保留行，普通逐笔选择与改写说明不算合并',()=>{
 const result=previouslyReviewed(inputs([],[],[row({oa:''})],[row({oa:'',category:'正常付款-预估付款'})])),group=C.duplicateReviewGroups(result)[0],[a,b]=group.records;
 assert.equal(C.confirmedDuplicateRecord(null),null);assert.equal(C.confirmedDuplicateRecord(group),null);assert.equal(C.confirmedDuplicateRecord(group,{[a.id]:{excluded:'否'},[b.id]:{excluded:'是',reason:'逐笔核对'}}),null);
 const selected=C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+a.id);assert.equal(C.confirmedDuplicateRecord(group,selected),a);assert.equal(C.confirmedDuplicateRecord({...group,canMerge:false},selected),null);
 const edited={...selected,[a.id]:{...selected[a.id],reason:'仅修改人工说明'}};assert.equal(C.confirmedDuplicateRecord(group,edited),null);assert.equal(C.confirmedDuplicateRecord(group,{[a.id]:selected[a.id]}),null);
 const switched=C.applyDuplicateReviewDecision(result,selected,group.id,'keep:'+b.id);assert.equal(C.confirmedDuplicateRecord(group,switched),b);assert.equal(C.confirmedDuplicateRecord(group,C.applyDuplicateReviewDecision(result,switched,group.id,'separate')),null);assert.equal(C.confirmedDuplicateRecord(group,C.applyDuplicateReviewDecision(result,switched,group.id,'')),null);
});
test('编辑已合并行说明后重新应用原选择可恢复唯一比较关系，不残留旧合并依据',()=>{
 const values={oa:'',amount:14892,summary:'同一完整摘要'},i=inputs([],[row({...values,month:null})],[row(values)],[row({...values,category:'正常付款-预估付款'})]),initial=build(i),group=C.duplicateReviewGroups(initial)[0],kept=roleRows(initial,'ledger')[0],selected=C.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+kept.id),edited={...selected,[kept.id]:{...selected[kept.id],reason:'已补充新的核对说明'}};
 const restored=C.applyDuplicateReviewDecision(build(i,{decisions:selected}),edited,group.id,'keep:'+kept.id),next=build(i,{decisions:restored});assert.match(restored[kept.id].reason,/^已补充新的核对说明\n人工确认同笔款项，仅保留：/);assert.equal(next.comparison.rows.length,1);assert.equal(next.comparison.rows[0].systemRecordId,kept.id);assert.equal(next.comparison.rows[0].status,'一致');assert.equal(next.comparison.totals.differenceCents,0);assert.equal(next.records.find(r=>r.id===kept.id).monthKey,'');assert.equal(edited[kept.id].reason,'已补充新的核对说明');
});
test('一个大型关联问题按金额拆行，单桶确认不会自动确认其他金额',()=>{
 const i=inputs([],[row({oa:'',amount:403})],[row({oa:'',amount:403}),row({oa:'',amount:1134})],[]),result=build(i),groups=C.duplicateReviewGroups(result);
 assert.equal(result.issues.filter(i=>i.type==='duplicate').length,1);assert.equal(groups.length,2);
 const small=groups.find(g=>g.cents===40300),single=groups.find(g=>g.cents===113400);assert.equal(small.records.length,2);assert.equal(small.canMerge,true);assert.equal(single.records.length,1);assert.equal(single.canMerge,false);assert.match(single.restriction,/仅一条/);
 let decisions=C.applyDuplicateReviewDecision(result,{},small.id,'keep:'+small.records[0].id);assert(!decisions[single.records[0].id]);assert.equal(build(i,{decisions}).canExport,false);
 decisions=C.applyDuplicateReviewDecision(result,decisions,single.id,'separate');assert.equal(build(i,{decisions}).canExport,true);assert.equal(build(i,{decisions}).summary.totals.totalCents,153700);
 assert.deepEqual(C.duplicateReviewGroups(build(i,{decisions})).map(g=>g.id),groups.map(g=>g.id));
 const reset=C.applyDuplicateReviewDecision(result,decisions,small.id,'');assert.equal(reset[single.records[0].id].excluded,'否');assert.equal(build(i,{decisions:reset}).canExport,false);
});
test('快捷分组归一供应商主体但不混入不同供应商主体月份或金额，分类不拆组',()=>{
 const base=build(inputs([],[],[row({oa:''})])).records[0];
 const records=[{...base,id:'a',supplier:' 合成 供应商 ',subject:'浙江迈德斯特医疗器械科技有限公司',source:{...base.source,role:'ledger'}},{...base,id:'b',subject:'迈德斯特',category:'另一分类'},
  {...base,id:'c',supplier:'另一供应商'},{...base,id:'d',subject:'国源'},{...base,id:'e',monthKey:'2027-01',originalMonthKey:'2027-01'},{...base,id:'f',cents:20000}];
 const result={records,issues:[{id:'mixed',type:'duplicate',recordIds:records.map(r=>r.id)}]},groups=C.duplicateReviewGroups(result);
 assert.equal(groups.length,5);assert.deepEqual(groups[0].records.map(r=>r.id),['a','b']);assert.equal(groups[0].canMerge,true);assert(groups.slice(1).every(g=>!g.canMerge));
});
test('零金额允许快捷合并且仍按0显示',()=>{
 const i=inputs([],[],[row({oa:'',amount:0})],[row({oa:'',amount:0,category:'正常付款-预估付款'})]),result=previouslyReviewed(i),group=C.duplicateReviewGroups(result)[0];
 assert.equal(group.cents,0);assert.equal(group.canMerge,true);const decisions=C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+group.records[0].id);assert.equal(build(i,{decisions}).canExport,true);assert.equal(build(i,{decisions}).summary.totals.totalCents,0);
});
test('空金额只能逐笔核对，不合并选择不会绕过金额门禁',()=>{
 const i=inputs([],[row({oa:'',amount:null})],[row({oa:'',amount:null})]),result=build(i),group=C.duplicateReviewGroups(result)[0];
 assert.equal(group.cents,null);assert.equal(group.canMerge,false);assert.match(group.restriction,/金额未确定/);assert.throws(()=>C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+group.records[0].id),/金额未确定/);
 const decisions=C.applyDuplicateReviewDecision(result,{},group.id,'separate');assert.equal(build(i,{decisions}).canExport,false);
});
test('不同有效OA与同来源多笔均禁止快捷合并，确认不合并不改金额',()=>{
 for(const [i,pattern,count] of [[inputs([],[row({oa:'OA001'})],[row({oa:'OA002'})]),/不同OA/,2],[inputs([],[row({oa:''})],[row({oa:''}),row({oa:''})]),/同一来源/,3]]){
  const result=build(i),group=C.duplicateReviewGroups(result)[0];assert.equal(group.canMerge,false);assert.match(group.restriction,pattern);assert.throws(()=>C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+group.records[0].id),pattern);
  const decisions=C.applyDuplicateReviewDecision(result,{},group.id,'separate'),next=build(i,{decisions});assert.equal(next.summary.totals.totalCents,count*10000);assert.equal(next.canExport,true);
 }
});
test('未知身份、月份及来源类型不能快捷合并',()=>{
 const base=build(inputs([],[],[row({oa:''})])).records[0];
 for(const override of [{supplier:' '},{supplier:'待核对'},{supplier:'多家供应商'},{supplier:'多个供应商'},{subject:'/'},{monthKey:''},{monthKey:'2026-13'},{source:{...base.source,role:'unknown'}}]){
  const sourceOverride=Object.hasOwn(override,'monthKey')?{...override,originalMonthKey:override.monthKey}:override;
  const a={...base,id:'a',...sourceOverride},b={...base,id:'b',...sourceOverride,source:{...base.source,role:'manualBudget'}};
  const result={records:[a,b],issues:[{id:'missing',type:'duplicate',recordIds:['a','b']}]},group=C.duplicateReviewGroups(result)[0];assert.equal(group.canMerge,false,JSON.stringify(override));assert.throws(()=>C.applyDuplicateReviewDecision(result,{},group.id,'keep:a'));
 }
});
test('快捷选择校验组与记录归属，错误输入不修改旧决策与原结果',()=>{
 const i=inputs([],[row({oa:'',amount:403})],[row({oa:'',amount:403}),row({oa:'',amount:1134})]),result=build(i),groups=C.duplicateReviewGroups(result),old={other:{excluded:'是',reason:'原原因'}};
 const beforeResult=JSON.stringify(result),beforeOld=JSON.stringify(old);
 assert.throws(()=>C.applyDuplicateReviewDecision(result,old,'stale','separate'),/分组已变化/);
 assert.throws(()=>C.applyDuplicateReviewDecision(result,old,groups[0].id,'keep:'+groups[1].records[0].id),/不属于/);
 for(const choice of ['merge',null,{}])assert.throws(()=>C.applyDuplicateReviewDecision(result,old,groups[0].id,choice),/请选择/);
 assert.equal(JSON.stringify(result),beforeResult);assert.equal(JSON.stringify(old),beforeOld);assert.deepEqual(C.duplicateReviewGroups(null),[]);
});
test('同供应商三笔14892仅台账缺月时一行复核，快捷选择不回填任何来源月份',()=>{
 const values={supplier:'衡水缦德莱医疗器械有限公司',subject:'迈德斯特',oa:'',summary:'2026.10月货款',amount:14892};
 const i=inputs([],[row({...values,month:null,notes:'台账原备注'})],[row({...values,supplier:values.supplier+'\r',notes:'预估原备注'})],[row({...values,notes:'此款为预估',category:'正常付款-正常对账表'})]);
 const originalInput=JSON.stringify(i),result=build(i),originalResult=JSON.stringify(result),groups=C.duplicateReviewGroups(result),group=groups[0];
 assert.equal(result.issues.filter(i=>i.type==='duplicate').length,1);assert.equal(groups.length,1);assert.equal(group.records.length,3);assert.equal(group.records[0].monthKey,'');assert.equal(group.monthKey,'2026-12');assert.equal(group.monthInferred,true);assert.equal(group.canMerge,true);
 assert.equal(group.id,JSON.stringify([result.issues.find(i=>i.type==='duplicate').id,group.records[0].id]));assert.equal(JSON.stringify(result),originalResult);
 const months=result.records.map(r=>[r.id,r.month,r.monthKey,r.paymentTime,r.status,r.amount]);
 for(const kept of group.records){
  const decisions=C.applyDuplicateReviewDecision(result,{},group.id,'keep:'+kept.id),next=build(i,{decisions});
  assert.equal(Object.keys(decisions).length,3);assert.equal(next.canExport,kept.source.role!=='ledger');assert.equal(blocking(next).filter(i=>i.type==='paymentDate').length,kept.source.role==='ledger'?1:0);assert.equal(next.summary.totals.totalCents,1489200);assert.equal(next.records.filter(r=>r.excluded!=='是')[0].id,kept.id);
  assert.deepEqual(next.records.map(r=>[r.id,r.month,r.monthKey,r.paymentTime,r.status,r.amount]),months);assert.equal(C.toRow(roleRows(next,'ledger')[0])[0],null);
  assert.equal(next.comparison.rows.length,1);assert.equal(next.comparison.rows[0].systemRecordId,kept.id);assert.equal(next.comparison.rows[0].manualRecordId,result.manualRecords[0].id);assert.deepEqual(next.comparison.totals,{systemCents:1489200,manualCents:1489200,differenceCents:0});assert.equal(next.comparison.rows[0].status,'一致');assert.match(next.comparison.rows[0].comparisonNote,/手工基准来源：manualBudget.xlsx \/ Sheet1 第2行/);
  if(kept.source.role==='ledger'){assert.equal(next.summary.monthly[0].monthKey,'');assert.equal(next.summary.monthly.length,1);assert.equal(next.comparison.rows[0].paymentTime,'');assert.equal(next.comparison.rows[0].monthKey,'2026-12');assert.match(next.comparison.rows[0].comparisonNote,/手工预算月份（2026年12月）/);assert.match(next.comparison.rows[0].comparisonNote,/原记录付款月份、付款日期仍待核对/);assert.doesNotMatch(roleRows(next,'ledger')[0].notes,/按已确认合并的手工预算月份/);}
  const reset=C.applyDuplicateReviewDecision(next,decisions,group.id,'');assert.deepEqual(reset,{});const resetResult=build(i,{decisions:reset});assert.equal(resetResult.canExport,false);assert.equal(resetResult.comparison.rows.length,2);assert(resetResult.comparison.rows.every(r=>r.comparisonNote===''));
 }
 assert.equal(JSON.stringify(i),originalInput);assert.equal(JSON.stringify(result),originalResult);
});
test('空月保留行只有明确合并确认才沿手工月对比，不合并或普通逐笔剔除不建立该关系',()=>{
 const values={oa:'',amount:100,summary:'同一完整摘要'},i=inputs([],[row({...values,month:null})],[row(values)],[row({...values,category:'正常付款-预估付款'})]),initial=build(i),group=C.duplicateReviewGroups(initial)[0],ledger=roleRows(initial,'ledger')[0];
 const separate=C.applyDuplicateReviewDecision(initial,{},group.id,'separate'),separated=build(i,{decisions:separate});assert.equal(separated.summary.totals.totalCents,30000);assert.equal(separated.comparison.totals.systemCents,20000);assert(separated.comparison.rows.every(r=>r.comparisonNote===''));
 const individual=Object.fromEntries(group.records.map(r=>[r.id,{excluded:r.id===ledger.id?'否':'是',reason:'逐笔核对，本行按此处理'}])),single=build(i,{decisions:individual});assert.equal(single.summary.totals.totalCents,10000);assert.equal(single.comparison.rows.length,1);assert.equal(single.comparison.rows[0].status,'仅手工有');assert.equal(single.comparison.rows[0].comparisonNote,'');assert.equal(single.comparison.totals.systemCents,0);
 const confirmed=C.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+ledger.id),partial={...confirmed};delete partial[group.records.find(r=>r.id!==ledger.id).id];const pending=build(i,{decisions:partial});assert(pending.comparison.rows.every(r=>r.comparisonNote===''));assert.equal(pending.canExport,false,'金额对比一致仍需补齐保留记录的付款日期');assert(blocking(pending).every(i=>i.type==='paymentDate'));
});
test('已确认合并只关联当前唯一手工基准，分期、多手工、已知跨月或金额变更不能沿用关系',()=>{
 const values={oa:'',amount:100,summary:'同一完整摘要'},ledger=row({...values,month:null}),budget=row(values),manual=row({...values,category:'正常付款-预估付款'}),i=inputs([],[ledger],[budget],[manual]),initial=build(i),group=C.duplicateReviewGroups(initial)[0],kept=roleRows(initial,'ledger')[0],decisions=C.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+kept.id),note=decisions[kept.id].reason;
 for(const changed of [inputs([],[row({...values,month:serial('2027-01-01')})],[budget],[manual]),inputs([],[ledger,ledger],[budget],[manual]),inputs([],[ledger],[budget],[manual,manual]),inputs([],[ledger],[budget],[row({...values,amount:101,category:'正常付款-预估付款'})])]){
  const rows=build(changed).records,forged=Object.fromEntries(rows.map(r=>[r.id,{excluded:r.id===kept.id?'否':'是',reason:note}])),next=build(changed,{decisions:forged});assert(next.comparison.rows.every(r=>!r.comparisonNote.includes('已确认合并')&&r.status==='仅手工有'));assert(!next.comparison.rows.some(r=>r.systemRecordId===kept.id));assert.equal(next.summary.totals.totalCents,10000);
 }
 const known=inputs([],[row(values)],[budget],[manual]),knownInitial=build(known),knownGroup=C.duplicateReviewGroups(knownInitial)[0],knownKept=roleRows(knownInitial,'ledger')[0],knownResult=build(known,{decisions:C.applyDuplicateReviewDecision(knownInitial,{},knownGroup.id,'keep:'+knownKept.id)});assert.equal(knownResult.comparison.rows.length,1);assert.equal(knownResult.comparison.rows[0].category,'正常付款-正常对账表');assert.equal(knownResult.comparison.rows[0].status,'一致');assert.match(knownResult.comparison.rows[0].comparisonNote,/按已确认合并关系/);
});
test('已确认空月零金额可逐笔对比且不推断日期，确认一个金额组不处理其他组',()=>{
 const values={oa:'',summary:'同一完整摘要'},i=inputs([],[row({...values,amount:0,month:null}),row({...values,amount:100,month:null})],[row({...values,amount:0}),row({...values,amount:100})],[row({...values,amount:0,category:'正常付款-预估付款'}),row({...values,amount:100,category:'正常付款-预估付款'})]),initial=build(i),group=C.duplicateReviewGroups(initial).find(g=>g.cents===0),kept=group.records.find(r=>r.source.role==='ledger'),next=build(i,{decisions:C.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+kept.id)}),zero=next.comparison.rows.find(r=>r.systemRecordId===kept.id);
 assert(zero);assert.equal(zero.systemCents,0);assert.equal(zero.manualCents,0);assert.equal(zero.differenceCents,0);assert.equal(zero.status,'一致');assert.equal(zero.paymentTime,'');assert.equal(next.comparison.rows.filter(r=>r.comparisonNote).length,1);assert.equal(next.canExport,false);assert.equal(next.records.find(r=>r.id===kept.id).monthKey,'');
});
test('空月份存在两个匹配月份时不作桥接，明确不同月份仍分行',()=>{
 const values={oa:'',amount:14892,summary:'同一完整摘要'};
 const result=build(inputs([],[row({...values,month:null})],[row(values)],[row({...values,month:serial('2027-01-01'),category:'正常付款-预估付款'})])),groups=C.duplicateReviewGroups(result);
 assert.equal(result.issues.filter(i=>i.type==='duplicate').length,1);assert.equal(groups.length,3);assert.deepEqual(groups.map(g=>g.monthKey),['','2026-12','2027-01']);assert(groups.every(g=>!g.monthInferred&&!g.canMerge));
});
test('缺月份记录仅能借同身份金额及完整非空摘要的其他来源有效月份',()=>{
 const base=build(inputs([],[],[row({oa:'',subject:'迈德斯特',summary:'2026.10月货款'})])).records[0];
 const missing={...base,id:'missing',month:null,monthKey:'',originalMonthKey:'',source:{...base.source,role:'ledger'}};
 const cases=[{supplier:'另一供应商'},{subject:'国源'},{cents:base.cents+1},{summary:'另一笔2026.10月货款'},{summary:''},{source:{...base.source,role:'ledger'}},{monthKey:'2026-13'},{monthKey:''}];
 for(const changed of cases){
  const other={...base,id:'known',...changed,...(Object.hasOwn(changed,'monthKey')?{originalMonthKey:changed.monthKey}:{})},result={records:[missing,other],issues:[{id:'candidate',type:'duplicate',recordIds:['missing','known']}]},before=JSON.stringify(result),group=C.duplicateReviewGroups(result).find(g=>g.records.includes(missing));
  assert.equal(group.monthKey,'',JSON.stringify(changed));assert.equal(group.monthInferred,false);assert.equal(group.canMerge,false);assert.equal(JSON.stringify(result),before);
 }
 for(const summary of ['','  ']){
  const r={...missing,summary},result={records:[r,{...base,id:'known'}],issues:[{id:'empty-summary',type:'duplicate',recordIds:[r.id,'known']}]};
  const group=C.duplicateReviewGroups(result).find(g=>g.records.includes(r));assert.equal(group.monthKey,'');assert.equal(group.monthInferred,false);
 }
 const explicit={...missing,monthKey:'2026-13',originalMonthKey:'2026-13'},invalidResult={records:[explicit,{...base,id:'known'}],issues:[{id:'invalid',type:'duplicate',recordIds:[explicit.id,'known']}]};
 const invalid=C.duplicateReviewGroups(invalidResult).find(g=>g.records.includes(explicit));assert.equal(invalid.monthKey,'2026-13');assert.equal(invalid.monthInferred,false);assert.equal(invalid.canMerge,false);
});

test('对比一致自动通过，旧无OA重复参考提示不再要求第二次确认',()=>{
 const n=row({oa:'',category:'正常付款-谈判付款表'}),l=row({oa:'',category:'正常付款-正常对账表'}),i=inputs([n],[l],[],[n,l]),before=JSON.stringify(i),result=build(i);
 assert(result.issues.some(issue=>issue.type==='duplicate'&&!issue.blocking&&!issue.resolved));assert(result.comparison.rows.every(r=>r.status==='一致'&&r.reviewed));assert.equal(result.pendingComparisonCount,0);assert.equal(result.comparison.pendingCount,0);assert.equal(result.canExport,true);assert.equal(result.summary.totals.totalCents,20000);assert.equal(JSON.stringify(i),before);
});
test('逐笔金额差异只需一次保留或剔除，理由不算选择，撤销恢复待确认',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({category,amount:100})],[],[row({category,amount:105})]),before=JSON.stringify(i),initial=build(i),id=initial.records[0].id,manualId=initial.manualRecords[0].id;
 assert.equal(initial.comparison.rows[0].status,'金额差异');assert.equal(initial.canExport,false);assert.equal(initial.pendingComparisonCount,1);assert.equal(blocking(initial)[0].type,'comparison');
 for(const decision of [{reason:'尚未决定'},{excluded:'',reason:'尚未决定'}]){const pending=build(i,{decisions:{[id]:decision}});assert.equal(pending.canExport,false);assert.equal(pending.pendingComparisonCount,1);}
 for(const excluded of ['否','是']){
  const decisions={[id]:{excluded}},saved=JSON.stringify(decisions),result=build(i,{decisions}),comp=result.comparison.rows[0];assert.equal(result.canExport,true);assert.equal(result.pendingComparisonCount,0);assert(comp.reviewed);assert(comp.reviewRecordIds.includes(id));assert(comp.reviewRecordIds.includes(manualId));assert(result.issues.some(issue=>issue.type==='comparison'&&issue.resolved));assert.equal(comp.manualCents,10500);assert.equal(comp.systemCents,excluded==='是'?0:10000);
  if(excluded==='是'){assert.equal(comp.systemRecordId,'');assert.equal(comp.status,'仅手工有');assert.match(comp.comparisonNote,/ledger.xlsx.*正常付款.*第2行/);assert.equal(result.records[0].excluded,'是');assert.equal(result.manualRecords[0].excluded,'否');}
  assert.equal(JSON.stringify(decisions),saved);
 }
 const reset=build(i,{decisions:{}});assert.equal(reset.canExport,false);assert.equal(reset.pendingComparisonCount,1);assert.equal(reset.comparison.rows[0].comparisonNote,'');assert.equal(JSON.stringify(i),before);
});
test('仅系统和仅手工各自确认，不跨不同月份或歧义款项沿用剔除决定',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({category,supplier:'仅系统',amount:0})],[],[row({category,supplier:'仅手工',amount:0})]),initial=build(i),systemId=initial.records[0].id,manualId=initial.manualRecords[0].id;
 assert.equal(initial.pendingComparisonCount,2);const once=build(i,{decisions:{[systemId]:{excluded:'否'}}});assert.equal(once.pendingComparisonCount,1);assert.equal(once.canExport,false);
 for(const excluded of ['否','是']){const result=build(i,{decisions:{[systemId]:{excluded:'否'},[manualId]:{excluded}}});assert.equal(result.pendingComparisonCount,0);assert.equal(result.canExport,true);assert.equal(result.summary.totals.totalCents,0);assert.equal(result.comparison.totals.manualCents,0);}
 const same=row({category,oa:'',amount:100}),ambiguous=inputs([],[same,same],[],[row({category,oa:'',amount:105})]),a=build(ambiguous),decisions=Object.fromEntries(a.records.map(r=>[r.id,{excluded:'是'}])),pending=build(ambiguous,{decisions});assert.equal(pending.pendingComparisonCount,1);assert.equal(pending.comparison.rows[0].reviewRecordIds.length,1);assert.equal(pending.canExport,false);
 const different=inputs([],[row({category,month:serial('2027-01-01')})],[],[row({category})]),d=build(different),later=build(different,{decisions:{[d.records[0].id]:{excluded:'是'}}});assert.equal(later.pendingComparisonCount,1);assert.equal(later.canExport,false);assert.equal(later.comparison.rows[0].comparisonNote,'');
});
test('没有手工表或非起月不新增确认，起月不一致已有同组决定只确认一次',()=>{
 const common={oa:'',amount:100},plain=inputs([],[row(common)],[row(common)]),without=build(plain);assert.equal(without.comparison,null);assert.equal(without.pendingComparisonCount,0);assert.equal(without.canExport,true);assert(without.issues.some(i=>i.type==='duplicate'&&!i.blocking));
 const later=inputs([],[row({...common,month:serial('2027-01-01')})],[row({...common,month:serial('2027-01-01')})],[]),future=build(later);assert.equal(future.comparison.rows.length,0);assert.equal(future.canExport,true);
 const i=inputs([],[row(common)],[row(common)],[]),initial=build(i),group=C.duplicateReviewGroups(initial)[0];assert.equal(initial.pendingComparisonCount,2);
 for(const choice of ['separate','keep:'+group.records[0].id]){const decisions=C.applyDuplicateReviewDecision(initial,{},group.id,choice),result=build(i,{decisions});assert.equal(result.pendingComparisonCount,0);assert.equal(result.canExport,true);const reset=C.applyDuplicateReviewDecision(result,decisions,group.id,'');assert.equal(build(i,{decisions:reset}).pendingComparisonCount,2);}
});
test('对比选择不能绕过空金额、公式错误、结构错误或金额溢出门禁',()=>{
 const category='正常付款-正常对账表';
 for(const cell of [{t:'s',v:''},{t:'n',f:'SUM(Z1:Z2)'},{t:'e',v:15,w:'#VALUE!'}]){
  const i=inputs([],[row({category})],[],[row({category,amount:105})]);i.ledger.book.Sheets.正常付款.F2=cell;const initial=build(i),id=initial.records[0].id;
  const kept=build(i,{decisions:{[id]:{excluded:'否'}}});assert.equal(kept.pendingComparisonCount,0);assert.equal(kept.canExport,false);assert(blocking(kept).some(issue=>issue.type==='amount'));
  const noReason=build(i,{decisions:{[id]:{excluded:'是'}}});assert.equal(noReason.canExport,false,'金额异常剔除仍需要原有原因');
 }
 const manualBad=inputs([],[row({category})],[],[row({category,amount:null})]),m=build(manualBad),selected=Object.fromEntries([...m.records,...m.manualRecords].map(r=>[r.id,{excluded:'是',reason:'已确认'}]));assert.equal(build(manualBad,{decisions:selected}).canExport,false,'手工原基准空金额仍阻断');
 const huge=inputs([],[row({category,amount:60000000000000,oa:'HUGE001'}),row({category,amount:60000000000000,oa:'HUGE002'})],[],[]),h=build(huge),confirmed=Object.fromEntries(h.records.map(r=>[r.id,{excluded:'否'}])),overflow=build(huge,{decisions:confirmed});assert.equal(overflow.canExport,false);assert(blocking(overflow).some(issue=>issue.type==='error'&&/安全统计/.test(issue.message)));
 const malformed=inputs();malformed.ledger.book.Sheets.正常付款=X.utils.aoa_to_sheet([['无有效金额列'],['内容']]);assert.equal(build(malformed).canExport,false);
});

test('一致行仅填写说明仍自动通过且保留导出备注，不替不一致行作确认',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({category})],[],[row({category})]),initial=build(i),id=roleRows(initial,'ledger')[0].id,decisions={[id]:{excluded:'',reason:'已核对的付款备注'}};
 const consistent=build(i,{decisions});assert.equal(consistent.canExport,true);assert.equal(consistent.comparison.rows[0].status,'一致');assert.match(consistent.records[0].notes,/人工核对说明：已核对的付款备注/);assert.equal(decisions[id].excluded,'');
 const changed=inputs([],[row({category})],[],[row({category,amount:101})]),different=build(changed,{decisions});assert.equal(different.canExport,false);assert.equal(different.pendingComparisonCount,1);assert.match(different.records[0].notes,/已核对的付款备注/);
});

test('准确付款日期只接受有效完整公历日期，不以月份或非法日期通过',()=>{
 for(const date of ['1900-01-01','2000-02-29','2026-12-31','2028-02-29','9999-12-31'])assert.equal(C.isAccuratePaymentDate(date),true,date);
 for(const date of ['',null,undefined,0,serial('2026-12-01'),'2026-12','12月','2026/12/10','2026-2-01','2026-02-29','1900-02-29','2026-13-01','2026-04-31','2026-00-01','2026-12-00','1899-12-31','10000-01-01','2026-12-10T00:00:00Z',' 2026-12-10 ','待核对'])assert.equal(C.isAccuratePaymentDate(date),false,String(date));
});
test('保留记录的缺日付款时间阻止下载，包括一致行、零负金额和已支付；剔除免填',()=>{
 for(const month of [null,'','2026-12','2026-02-30','/'])for(const amount of [0,-5,100]){
  const i=inputs([],[row({month,amount,status:'已支付'})]),initial=build(i),r=initial.records[0];
  assert.equal(initial.canExport,false);assert.equal(r.requiresEstimatedPaymentDate,true);assert.equal(r.originalPaymentTime,r.paymentTime);assert.equal(r.originalMonth,month);assert.equal(r.originalMonthKey,r.monthKey);assert.equal(r.estimatedPaymentDate,'');assert.deepEqual(blocking(initial).filter(i=>i.type==='paymentDate').map(i=>i.recordIds),[[r.id]]);
  const removed=build(i,{decisions:{[r.id]:{excluded:'是',reason:'本笔不纳入'}}});assert.equal(removed.canExport,true);assert(!removed.issues.some(i=>i.type==='paymentDate'));assert.equal(removed.summary.totals.totalCents,0);
 }
 const sourceExcluded=build(inputs([],[row({month:null,excluded:'是'})]));assert.equal(sourceExcluded.canExport,true);assert(!sourceExcluded.issues.some(i=>i.type==='paymentDate'));
 const category='正常付款-正常对账表',same=row({month:'2026-12',category}),i=inputs([],[same],[],[same]),initial=build(i),id=initial.records[0].id;
 assert.equal(initial.comparison.rows[0].status,'一致');assert.equal(initial.pendingComparisonCount,0);assert.equal(initial.canExport,false);
 const filled=build(i,{decisions:{[id]:{estimatedPaymentDate:'2026-12-18'}}});assert.equal(filled.canExport,true);assert.equal(filled.comparison.rows[0].paymentTime,'2026-12-18');assert.equal(filled.comparison.rows[0].originalPaymentTime,'2026-12');assert.equal(filled.comparison.rows[0].requiresEstimatedPaymentDate,true);
});
test('人工日期同步付款月份与汇总，保留原月原文及来源，清空或无效日期重新阻止下载',()=>{
 for(const date1904 of [false,true]){
  const i=inputs([],[row({month:'2026-12',notes:'来源人工备注'})]);if(date1904)i.ledger.book.Workbook={WBProps:{date1904:true}};
  const before=JSON.stringify(i),initial=build(i),id=initial.records[0].id,decisions={[id]:{excluded:'否',reason:'确认到次月付款',estimatedPaymentDate:'2027-01-20'}},saved=JSON.stringify(decisions),next=build(i,{decisions}),r=next.records[0];
  assert.equal(next.canExport,true);assert.equal(r.paymentTime,'2027-01-20');assert.equal(r.monthKey,'2027-01');assert.equal(r.month,serial('2027-01-20')-(date1904?1462:0));assert.equal(r.originalPaymentTime,'2026-12');assert.equal(r.originalMonthKey,'2026-12');assert.equal(r.originalMonth,'2026-12');assert.equal(r.requiresEstimatedPaymentDate,true);assert.equal(r.estimatedPaymentDate,'2027-01-20');assert.deepEqual(r.source,initial.records[0].source);assert.equal(r.cents,initial.records[0].cents);assert.match(r.notes,/来源人工备注/);assert.match(r.notes,/原付款月份：2026年12月/);assert.deepEqual(next.summary.monthly.map(x=>[x.monthKey,x.totalCents]),[['2027-01',10000]]);assert.equal(JSON.stringify(i),before);assert.equal(JSON.stringify(decisions),saved);
  for(const estimatedPaymentDate of ['',null,0,'2027-02-29','待确认']){
   const reset=build(i,{decisions:{[id]:{...decisions[id],estimatedPaymentDate}}});assert.equal(reset.canExport,false);assert.equal(reset.records[0].paymentTime,'2026-12');assert.equal(reset.records[0].monthKey,'2026-12');assert(blocking(reset).some(i=>i.type==='paymentDate'));
  }
 }
 const i=inputs([],[row({month:serial('2026-12-10')})]),id=build(i).records[0].id,kept=build(i,{decisions:{[id]:{estimatedPaymentDate:'2027-01-20'}}});assert.equal(kept.records[0].requiresEstimatedPaymentDate,false);assert.equal(kept.records[0].paymentTime,'2026-12-10');assert.equal(kept.records[0].monthKey,'2026-12');
});
test('补日期不等于确认金额差异或把普通手工行补入系统，手工保留跨月仍保留原基准',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({month:'2026-12',category})],[],[row({category,amount:105})]),initial=build(i),id=initial.records[0].id;
 const dated=build(i,{decisions:{[id]:{estimatedPaymentDate:'2026-12-18'}}});assert.equal(dated.canExport,false);assert.equal(dated.pendingComparisonCount,1);assert(!dated.issues.some(i=>i.type==='paymentDate'));assert.equal(dated.comparison.rows[0].status,'金额差异');
 const only=inputs([],[],[],[row({month:'2026-12',category,notes:'手工原文',status:'已支付'})]),before=JSON.stringify(only),raw=build(only),m=raw.manualRecords[0],dateChoice={estimatedPaymentDate:'2027-01-20'};
 const noKeep=build(only,{decisions:{[m.id]:dateChoice}});assert.equal(noKeep.records.length,0);assert.equal(noKeep.canExport,false);assert.equal(noKeep.pendingComparisonCount,1);assert(!noKeep.issues.some(i=>i.type==='paymentDate'));
 const kept=build(only,{decisions:{[m.id]:{...dateChoice,excluded:'否',reason:'下一月付款'}}});assert.equal(kept.canExport,true);assert.equal(kept.records.length,1);assert.equal(kept.records[0].status,'待核对');assert.equal(kept.records[0].monthKey,'2027-01');assert.equal(kept.summary.totals.totalCents,10000);assert.equal(kept.summary.monthly[0].monthKey,'2027-01');assert.equal(kept.comparison.rows.length,1);assert.equal(kept.comparison.rows[0].systemRecordId,'');assert.equal(kept.comparison.rows[0].manualRecordId,m.id);assert.equal(kept.comparison.rows[0].reviewed,true);assert.equal(kept.comparison.rows[0].paymentTime,'2026-12');assert.match(kept.comparison.rows[0].comparisonNote,/系统预算已移至2027年1月/);assert.deepEqual(kept.comparison.totals,{systemCents:0,manualCents:10000,differenceCents:-10000});assert.deepEqual(kept.manualRecords,raw.manualRecords);assert.equal(JSON.stringify(only),before);
 const excluded=build(only,{decisions:{[m.id]:{excluded:'是',reason:'不纳入'}}});assert.equal(excluded.canExport,true);assert(!excluded.issues.some(i=>i.type==='paymentDate'));assert.deepEqual(excluded.manualRecords,raw.manualRecords);
});
test('已确认合并只补保留来源的日期，跨月后仍只计一笔且分组稳定，重置保留手填日期',()=>{
 const common={supplier:'日期合并供应商',subject:'迈德斯特',oa:'',summary:'同一货款',amount:14892},i=inputs([],[row({...common,month:null})],[row(common)],[row({...common,category:'正常付款-预估付款'})]),before=JSON.stringify(i),initial=build(i),group=C.duplicateReviewGroups(initial)[0],ledger=roleRows(initial,'ledger')[0];
 const decisions=C.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+ledger.id),unfilled=build(i,{decisions});assert.equal(unfilled.canExport,false);assert.equal(blocking(unfilled).filter(i=>i.type==='paymentDate').length,1);assert.equal(unfilled.records.find(r=>r.id===ledger.id).paymentTime,'');
 decisions[ledger.id].estimatedPaymentDate='2027-01-20';const stored=JSON.stringify(decisions),next=build(i,{decisions}),afterGroup=C.duplicateReviewGroups(next)[0];
 assert.equal(next.canExport,true);assert.equal(next.records.filter(r=>r.excluded!=='是').length,1);assert.equal(next.summary.totals.totalCents,1489200);assert.deepEqual(next.summary.monthly.map(r=>[r.monthKey,r.totalCents]),[['2027-01',1489200]]);assert.equal(afterGroup.id,group.id);assert.equal(afterGroup.monthKey,'2026-12');assert.equal(afterGroup.records.length,3);assert.equal(C.confirmedDuplicateRecord(afterGroup,decisions).id,ledger.id);assert.equal(next.records.find(r=>r.id===ledger.id).originalMonthKey,'');assert.equal(next.comparison.totals.systemCents,0);assert.equal(next.comparison.totals.manualCents,1489200);assert.deepEqual(next.manualRecords,initial.manualRecords);assert.equal(JSON.stringify(i),before);assert.equal(JSON.stringify(decisions),stored);
 const reset=C.applyDuplicateReviewDecision(next,decisions,group.id,'');assert.deepEqual(reset,{[ledger.id]:{excluded:'',reason:'',estimatedPaymentDate:'2027-01-20'}});const resetResult=build(i,{decisions:reset});assert.equal(C.confirmedDuplicateRecord(C.duplicateReviewGroups(resetResult)[0],reset),null);assert.equal(resetResult.records.find(r=>r.id===ledger.id).paymentTime,'2027-01-20');assert.equal(resetResult.canExport,false);
});
test('自动OA去重不借用已删来源的日期，人工日期也不改变源去重及分期次数',()=>{
 const i=inputs([row({month:'2026-12'})],[row({month:serial('2026-12-18')})]),initial=build(i),id=initial.records[0].id;
 assert.equal(initial.records.length,1);assert.equal(initial.deleted.length,1);assert.equal(initial.records[0].source.role,'negotiated');assert.equal(initial.canExport,false);assert.equal(initial.records[0].paymentTime,'2026-12');
 const next=build(i,{decisions:{[id]:{estimatedPaymentDate:'2027-01-20'}}});assert.equal(next.canExport,true);assert.equal(next.records.length,1);assert.equal(next.deleted.length,1);assert.equal(next.summary.totals.totalCents,10000);assert.equal(next.summary.monthly[0].monthKey,'2027-01');
 const many=inputs([],[row({month:'2026-12'}),row({month:'2026-12'})]),first=build(many),decisions=Object.fromEntries(first.records.map(r=>[r.id,{estimatedPaymentDate:'2027-01-20'}])),result=build(many,{decisions});assert.equal(result.records.length,2);assert.equal(result.summary.totals.totalCents,20000);assert.equal(result.canExport,true);
});
test('跨月补填不沿用旧月份的已付凭据',()=>{
 const category='正常付款-正常对账表',i=inputs([],[row({status:'已支付',category})],[],[row({month:'2026-12',status:'已支付',category})]),initial=build(i),ledger=initial.records[0],manual=initial.manualRecords[0];
 const next=build(i,{decisions:{[ledger.id]:{excluded:'是',reason:'改用手工预算'},[manual.id]:{excluded:'否',estimatedPaymentDate:'2027-01-20'}}}),r=next.records.find(r=>r.id===manual.id);assert.equal(r.monthKey,'2027-01');assert.equal(r.status,'待核对');assert.equal(next.summary.totals.paidCents,0);assert.equal(next.summary.totals.totalCents,10000);assert.match(r.notes,/付款依据月份不同/);assert.equal(next.canExport,true);
});
test('手工预估只补跨月日期仍需确认原月金额差异，确认后金额不重复计入',()=>{
 const i=inputs([],[],[],[row({month:'2026-12',category:'正常付款-预估付款',oa:''})]),initial=build(i),id=initial.records[0].id,dateChoice={estimatedPaymentDate:'2027-01-20'},dated=build(i,{decisions:{[id]:dateChoice}});
 assert.equal(dated.records.length,1);assert.equal(dated.records[0].monthKey,'2027-01');assert.equal(dated.summary.totals.totalCents,10000);assert.equal(dated.summary.monthly[0].monthKey,'2027-01');assert.equal(dated.comparison.rows.length,1);assert.equal(dated.comparison.rows[0].status,'仅手工有');assert.equal(dated.comparison.rows[0].reviewed,false);assert.equal(dated.pendingComparisonCount,1);assert.equal(dated.canExport,false);assert(!dated.issues.some(i=>i.type==='paymentDate'));assert.doesNotMatch(dated.comparison.rows[0].comparisonNote,/已确认/);assert.deepEqual(dated.manualRecords,initial.manualRecords);
 const kept=build(i,{decisions:{[id]:{...dateChoice,excluded:'否',reason:'确认转至下月'}}});assert.equal(kept.canExport,true);assert.equal(kept.pendingComparisonCount,0);assert.equal(kept.records.length,1);assert.equal(kept.summary.totals.totalCents,10000);assert.deepEqual(kept.comparison.totals,{systemCents:0,manualCents:10000,differenceCents:-10000});
});
test('跨月补日期后剔除恢复原日期月份但不清除填写，再保留时重新应用',()=>{
 for(const category of ['正常付款-正常对账表','正常付款-预估付款']){
  const i=inputs([],[],[],[row({month:'2026-12',category})]),before=JSON.stringify(i),original=build(i),id=original.manualRecords[0].id;
  const decisions={[id]:{excluded:'否',reason:'核对后延期',estimatedPaymentDate:'2027-01-20'}},kept=build(i,{decisions});assert.equal(kept.records[0].monthKey,'2027-01');assert.equal(kept.summary.totals.totalCents,10000);
  const removedDecisions={[id]:{...decisions[id],excluded:'是'}},saved=JSON.stringify(removedDecisions),removed=build(i,{decisions:removedDecisions}),r=removed.records[0];
  assert.equal(r.excluded,'是');assert.equal(r.paymentTime,'2026-12');assert.equal(r.month,'2026-12');assert.equal(r.monthKey,'2026-12');assert.equal(r.originalMonthKey,'2026-12');assert.equal(r.estimatedPaymentDate,'2027-01-20');assert.equal(r.requiresEstimatedPaymentDate,true);assert.equal(removed.canExport,true);assert(!removed.issues.some(i=>i.type==='paymentDate'));assert.equal(removed.summary.totals.totalCents,0);assert.deepEqual(removed.comparison.totals,{systemCents:0,manualCents:10000,differenceCents:-10000});assert.equal(removed.comparison.rows[0].paymentTime,'2026-12');assert.doesNotMatch(r.notes,/人工填写预计付款日期/);assert.equal(JSON.stringify(removedDecisions),saved);
  const restored=build(i,{decisions:{[id]:{...removedDecisions[id],excluded:'否'}}});assert.equal(restored.canExport,true);assert.equal(restored.records[0].paymentTime,'2027-01-20');assert.equal(restored.records[0].monthKey,'2027-01');assert.equal(restored.summary.totals.totalCents,10000);assert.equal(restored.records[0].estimatedPaymentDate,'2027-01-20');assert.deepEqual(restored.manualRecords,original.manualRecords);assert.equal(JSON.stringify(i),before);
 }
});
