const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixture,set,append,ID,AH,OH,book}=require('./funds-progress-fixtures.cjs');
function input(kind='谈判付款-谈判付款表'){
 const i=fixture();
 i.applications.book=book('付款申请汇总',[[...AH,'是否已付款'],['2026-12-02','合成供应商1','迈德斯特',ID(1),100,kind,'']]);
 i.oa.book=book('Sheet0',[[...OH,'业务所属公司'],[ID(1),'合成供应商1',100,'归档抄送','','归档','申请人','[出纳执行]\n同意\n出纳 2026-12-10 16:12:12','浙江迈德斯特医疗器械科技有限公司']]);
 return i;
}
const state=r=>r.progressRows[0][r.progressHeaders.indexOf('是否已付款')].v;
test('谈判表两类付款申请状态空白时，唯一同供应商主体同额归档OA补判已付款',()=>{
 for(const kind of ['谈判付款','正常付款-谈判付款表','谈判付款-谈判付款表']){
  const i=input(kind),before=JSON.stringify(i),r=C.build(i);
  assert.equal(state(r),'已付款');assert.match(r.progressEvidence[0],/OA归档.*100\.00/);assert.equal(JSON.stringify(i),before);
  assert.equal(r.progressRows[0][6].t,'n');assert.equal(r.progressRows[0][6].z,'0.00');
  append(i,'oa',X.utils.sheet_to_json(i.oa.book.Sheets.Sheet0,{header:1})[1]);assert.equal(state(C.build(i)),'已付款','重复导出不制造冲突');
 }
});
test('申请明确填写的付款状态和异常值不被归档覆盖，重新申请优先',()=>{
 for(const [value,wanted]of [['是','已付款'],['2026-12-10','已付款'],['否','未付款'],['待确认','待核对'],[0,'待核对'],[{t:'e',v:23,w:'#REF!'},'待核对'],[{t:'n',f:'A99'},'待核对']]){
  const i=input();set(i,'applications','是否已付款',2,value);assert.equal(state(C.build(i)),wanted);
 }
 const i=input();X.utils.sheet_add_aoa(i.applications.book.Sheets.付款申请汇总,[['核对说明'],['重新申请']],{origin:'H1'});assert.equal(state(C.build(i)),'重新申请');
});
test('归档回退仍校验身份金额和退汇反证，未归档不凭同意判为已付款',()=>{
 const changes=[
  i=>set(i,'oa','收款单位',2,'其他供应商'),i=>set(i,'oa','业务所属公司',2,'杭州国源养老科技有限公司'),
  ...['',0,-1,{t:'e',v:23,w:'#REF!'}].map(v=>i=>set(i,'oa','付款金额',2,v)),
  ...['',0,-1,101].map(v=>i=>set(i,'applications','本次申请付款金额',2,v)),
  i=>set(i,'oa','流程状态',2,'未归档'),i=>set(i,'oa','当前节点',2,{t:'e',v:23,w:'#REF!'}),
  i=>set(i,'oa','签字意见',2,'[出纳执行]\n付款已撤回\n出纳 2026-12-11 10:00:00'),
  i=>set(i,'oa','签字意见',2,'[出纳执行]\n已支付40元\n出纳 2026-12-11 10:00:00'),
  ...[{t:'e',v:23,w:'#REF!'},{t:'n',f:'A99'}].map(v=>i=>set(i,'oa','签字意见',2,v)),
  i=>set(i,'applications','流程编码',2,''),i=>set(i,'applications','流程编码',2,ID(1)+' / '+ID(2)),
  i=>{const row=X.utils.sheet_to_json(i.oa.book.Sheets.Sheet0,{header:1})[1];row[2]=200;append(i,'oa',row);}
 ];
 for(const change of changes){const i=input();change(i);assert.equal(state(C.build(i)),'待核对',String(change));}
});
test('分批申请空白状态只接受本批唯一出纳金额，不以归档或旧已付批注代替',()=>{
 const i=input();set(i,'applications','本次申请付款金额',2,40);
 assert.equal(state(C.build(i)),'待核对');
 set(i,'oa','签字意见',2,'[出纳执行]\n部分支付40元\n出纳 2026-12-10 16:12:12');
 assert.equal(state(C.build(i)),'已付款');
 set(i,'applications','本次申请付款金额',2,60);assert.equal(state(C.build(i)),'待核对');
 i.negotiated.book.Sheets[i.negotiated.book.SheetNames[0]].N2.c=[{a:'人工',t:'付款时间：2026年11月9日已支付'}];
 assert.equal(state(C.build(i)),'待核对');
});
test('谈判逐日汇总沿用唯一关联申请的已付款结果',()=>{
 const i=input();set(i,'applications','本次申请付款金额',2,40);set(i,'oa','付款金额',2,40);
 const r=C.build(i);assert.equal(state(r),'已付款');
 assert.equal(r.negotiatedSummaryRows[0][r.negotiatedSummaryHeaders.indexOf('是否已付款')].v,'是');
 assert.equal(r.negotiatedSummaryRows[1][r.negotiatedSummaryHeaders.indexOf('是否已付款')].v,'待核对');
});
