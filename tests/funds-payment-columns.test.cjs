const test=require('node:test'),assert=require('node:assert/strict');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');

const FRONT=['对接人','供应商全称','付款主体','合同编号','本次申请付款金额','付款事由','应付时间','账期'];
const LH=['所属月份','供应商名称','付款主体','对公付款0A流程号','开票时间','开票金额','摘要','申请付款金额','应付款时间','OA合同编号','合同总金额','已付金额','是否结清','剩余金额','是否谈判付款','是否提交付款申请单'];
const NH=['人工前列','供应商','付款主体','对公付款0A流程号','摘要','申请付款金额','应付款时间','已付金额','剩余金额','是否结清','是否谈判分批','谈判明细','分批总金额','核对','2026年11月2日','人工尾列'];
const id='MDST-DGFK20261001001',normalId='MDST-DGFK20261001002';
function book(name,headers,records){const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers,...records.map(r=>headers.map(h=>r[h]??''))]),name);return b;}
function fixture({term,negTerm,owners={}}={}){
 const normal={'所属月份':'2026年10月','供应商名称':'合成正常供应商','付款主体':'迈德斯特','对公付款0A流程号':normalId,'开票时间':'2026年10月1日','开票金额':100,'摘要':'原正常事由','申请付款金额':100,'应付款时间':'2026年11月18日','OA合同编号':'保留真正合同编号','合同总金额':500,'已付金额':0,'是否结清':'否','剩余金额':100,'是否谈判付款':'否','是否提交付款申请单':''};
 const ledgerHeaders=term===undefined?LH:[...LH,'账期'];
 const ledger=book('对账明细-徐英1101',ledgerHeaders,[{...normal,'账期':term}]);
 for(const p of C.PEOPLE.filter(p=>p!=='徐英'))X.utils.book_append_sheet(ledger,X.utils.aoa_to_sheet([LH]),'对账明细-'+p);
 const neg={'人工前列':'原手填前','供应商':'合成谈判供应商','付款主体':'国源','对公付款0A流程号':id,'摘要':'原谈判事由','申请付款金额':200,'应付款时间':'2027年2月1日','已付金额':0,'剩余金额':200,'是否结清':'否','是否谈判分批':'是','谈判明细':'11月2日－200.00','分批总金额':200,'核对':'一致','2026年11月2日':200,'人工尾列':'原手填后',...owners,'账期':negTerm};
 const negHeaders=[...NH,...Object.keys(owners),...(negTerm===undefined?[]:['账期'])];
 const negotiated=book('11月谈判付款主表',negHeaders,[neg]);
 const appHeaders=['申请日期','供应商全称','付款主体','流程编码','本次申请付款金额','付款分类'];
 const oaHeaders=['流程编号','收款单位','付款金额',...C.FLOW_FIELDS];
 return {ledger:{book:ledger,name:'本次台账.xlsx'},negotiated:{book:negotiated,name:'本次谈判.xlsx'},applications:{book:book('付款申请汇总',appHeaders,[]),name:'本次申请.xlsx'},oa:{book:book('Sheet0',oaHeaders,[{流程编号:id,收款单位:neg.供应商,付款金额:200},{流程编号:normalId,收款单位:normal.供应商名称,付款金额:100}]),name:'本次OA.xlsx'}};
}
const normalRow=r=>Object.fromEntries(r.normalHeaders.map((h,c)=>[h,r.normalRows[0][c]]));
const negRow=r=>Object.fromEntries(r.negotiated.headers.map((h,c)=>[h,r.negotiated.rows[0][c]]));
function addSupplierTerm(input,term,{owner='李奇',supplier='合成谈判供应商'}={}){
 const name=input.ledger.book.SheetNames.find(n=>n.startsWith('对账明细-'+owner)),sheet=input.ledger.book.Sheets[name];
 const headers=[...LH,'账期'];X.utils.sheet_add_aoa(sheet,[headers],{origin:'A1'});
 const record={'供应商名称':supplier,'付款主体':'迈德斯特','申请付款金额':999,'是否谈判付款':'是','账期':term};
 X.utils.sheet_add_aoa(sheet,[headers.map(h=>record[h]??'')],{origin:-1});
}

test('两张付款表前八列一致，OA编号映射合同编号，其他正常付款字段保留',()=>{
 const input=fixture({term:'月结30天',negTerm:'90天',owners:{跟单员:'原谈判对接人'}}),before=JSON.stringify(input),r=C.build(input),normal=normalRow(r),neg=negRow(r);
 assert.deepEqual(C.PAYMENT_HEADERS,FRONT);assert.deepEqual(r.normalHeaders.slice(0,8),FRONT);
 assert.deepEqual(r.negotiated.columnOrder.slice(0,8).map(c=>r.negotiated.headers[c]),FRONT);
 assert.equal(r.normalHeaders.length,28);assert.equal(new Set(r.normalHeaders).size,28);
 assert.deepEqual(FRONT.slice(0,6).map(h=>normal[h].v),['徐英','合成正常供应商','迈德斯特',normalId,100,'原正常事由']);
 assert.equal(normal['账期'].v,'月结30天');assert.equal(normal['OA合同编号'].v,'保留真正合同编号');
 assert.deepEqual(FRONT.slice(0,6).map(h=>neg[h].v),['原谈判对接人','合成谈判供应商','国源',id,200,'原谈判事由']);
 assert.equal(neg['账期'].v,'90天');assert.equal(neg['应付时间'].v,'2027年2月1日');
 for(const old of ['跟单员','供应商名称','对公付款0A流程号','摘要','申请付款金额','应付款时间'])assert(!r.normalHeaders.includes(old),old);
 assert.equal(JSON.stringify(input),before);
});

test('正常付款纯数字账期按票到天数显示，保留零值、文字条款及公式结果，不改动来源',()=>{
 for(const [term,expected] of [[undefined,''],['',''],[0,'票到0天'],[30,'票到30天'],[60,'票到60天'],['30','票到30天'],[' ３０.００　','票到30天'],['45天','45天'],['月结30天','月结30天'],['票到30天','票到30天'],['30/60天','30/60天'],['3 0','3 0'],[-30,-30],[30.5,30.5],['50%承兑','50%承兑'],[true,true],[{t:'n',f:'15+15',v:30},'票到30天'],[{t:'s',f:'"30"',v:'30'},'票到30天'],[{t:'s',f:'"月结"&"60天"',v:'月结60天'},'月结60天']]){
  const input=fixture({term}),before=JSON.stringify(input),r=C.build(input),cell=normalRow(r)['账期'];
  assert.equal(cell.v,expected);assert.equal(cell.t,typeof expected==='number'?'n':'s');assert.equal(cell.f,undefined);
  assert(!r.issues.some(q=>q.message.includes('账期')));assert.equal(JSON.stringify(input),before);
 }
});

test('正常付款账期公式错误或缺少计算结果必须提示来源，不当零或空白',()=>{
 for(const term of [{t:'n',f:'A99'},{t:'e',f:'A99',v:23,w:'#REF!'}]){
  const input=fixture({term}),before=JSON.stringify(input),r=C.build(input),problem=r.issues.find(q=>q.kind==='formula'&&q.message.includes('账期'));
  assert(problem);assert.equal(problem.source.file,'本次台账.xlsx');assert.equal(problem.source.sheet,'对账明细-徐英1101');assert.equal(problem.source.row,2);
  assert.equal(problem.resolved,false);assert.equal(normalRow(r)['账期'].v,term.w||'公式结果不可用');assert.equal(JSON.stringify(input),before);
 }
});

test('无匹配供应商账期时保留谈判源值；手工列、批次和公式仍保留源坐标',()=>{
 for(const negTerm of [undefined,'',0,'按合同', {t:'n',v:90,f:'30*3'}, {t:'e',v:23,f:'A99',w:'#REF!'}]){
  const input=fixture({term:30,negTerm}),sheet=input.negotiated.book.Sheets['11月谈判付款主表'];
  sheet.M2={t:'n',v:200,f:'SUM(O2:O2)'};sheet.O2.c=[{a:'手工',t:'人工付款批注'}];sheet.O2.s={fill:{fgColor:{rgb:'FF8800'}}};
  const before=JSON.stringify(input),r=C.build(input),n=r.negotiated,term=negRow(r)['账期'];
  if(typeof negTerm==='object')assert.deepEqual(term,negTerm);else assert.equal(term.v,negTerm??'');
  assert.deepEqual(n.rows[0][12],sheet.M2);assert.deepEqual(n.rows[0][14],sheet.O2);assert.equal(n.rows[0][0].v,'原手填前');assert.equal(n.rows[0][15].v,'原手填后');
  assert.deepEqual(n.columnOrder.slice(8),n.headers.map((_,c)=>c).filter(c=>!n.leadingColumns.includes(c)));
  assert.equal(n.columnOrder.length,n.headers.length);assert.equal(new Set(n.columnOrder).size,n.headers.length);assert.equal(JSON.stringify(input),before);
 }
});

test('谈判账期跨人员按供应商取台账，不要求付款主体、OA号或金额相同',()=>{
 for(const owner of C.PEOPLE)for(const [term,expected] of [[30,'票到30天'],['60','票到60天'],[0,'票到0天'],['月结45天','月结45天'],[{t:'n',v:90,f:'30*3'},'票到90天']]){
  const input=fixture({negTerm:'旧账期'});addSupplierTerm(input,term,{owner,supplier:' 合成谈判供应商 '});
  const before=JSON.stringify(input),result=C.build(input),row=negRow(result);
  assert.equal(row.账期.v,expected);assert.equal(row.账期.f,undefined);assert.equal(row.账期.t,'s');
  assert.equal(row.应付时间.v,'2027年2月1日');assert.equal(row.付款主体.v,'国源');assert.equal(row.本次申请付款金额.v,200);
  assert(!result.issues.some(q=>q.kind==='payment-terms'));assert.equal(JSON.stringify(input),before);
 }
});

test('同供应商一致账期去重，空白忽略；不同供应商及缺失账期不能覆盖谈判原值',()=>{
 const input=fixture({negTerm:'旧账期'});
 for(const [owner,term] of [['李奇',30],['徐英','30'],['操思敏','票到30天'],['孙立柱',' ３０.００ '],['邢芳芳','']])addSupplierTerm(input,term,{owner});
 let result=C.build(input);assert.equal(negRow(result).账期.v,'票到30天');assert(!result.issues.some(q=>q.kind==='payment-terms'));
 const missing=fixture({negTerm:'旧账期'});addSupplierTerm(missing,'');addSupplierTerm(missing,60,{supplier:'合成谈判供应商分公司'});
 result=C.build(missing);assert.equal(negRow(result).账期.v,'旧账期');assert(!result.issues.some(q=>q.kind==='payment-terms'));
});

test('供应商名录账期优先用于正常和谈判付款，未匹配或空白回退台账，源文件不变',()=>{
 for(const header of ['供应商名称','供应商全称','供应商'])for(const term of [0,60,'票到90天']){
  const input=fixture({term:30,negTerm:'原谈判账期'});addSupplierTerm(input,30);
  input.supplierDirectory={name:'名录.xlsx',book:book('供应商名录',[header,'账期'],[{[header]:'合成正常供应商','账期':term},{[header]:'合成谈判供应商','账期':term}])};
  const before=JSON.stringify(input),result=C.build(input),expected=typeof term==='number'?'票到'+term+'天':term;
  assert.equal(normalRow(result).账期.v,expected);assert.equal(negRow(result).账期.v,expected);assert(!result.issues.some(q=>q.kind==='payment-terms'));assert.equal(JSON.stringify(input),before);
 }
 const input=fixture({term:30,negTerm:'旧值'});addSupplierTerm(input,60);
 input.supplierDirectory={name:'名录.xlsx',book:book('名录',['供应商名称','账期'],[{供应商名称:'合成正常供应商',账期:''},{供应商名称:'其他供应商',账期:90}])};
 const result=C.build(input);assert.equal(normalRow(result).账期.v,'票到30天');assert.equal(negRow(result).账期.v,'票到60天');
});

test('名录同供应商账期冲突或公式异常必须核对，不自动使用低优先级台账',()=>{
 for(const terms of [[30,60],[30,{t:'e',v:23,w:'#REF!'}],[{t:'n',f:'A9'}]]){
  const input=fixture({term:90,negTerm:'旧值'});addSupplierTerm(input,90);
  input.supplierDirectory={name:'名录.xlsx',book:book('名录',['供应商名称','账期'],terms.flatMap(账期=>['合成正常供应商','合成谈判供应商'].map(供应商名称=>({供应商名称,账期}))))};
  const result=C.build(input),issues=result.issues.filter(q=>q.kind==='payment-terms');assert.equal(issues.length,2);assert(issues.every(q=>!q.resolved&&q.message.startsWith('供应商名录中')));
  assert.equal(normalRow(result).账期.v,'票到90天');assert.equal(negRow(result).账期.v,'旧值');
  if(terms.length>1){const decisions=Object.fromEntries(issues.map(q=>[q.id,[q.choices.find(c=>c.label==='30天').value]])),confirmed=C.build(input,decisions);assert.equal(normalRow(confirmed).账期.v,'票到30天');assert.equal(negRow(confirmed).账期.v,'票到30天');}
 }
});

test('供应商名录缺少必需表头或多张候选表时明确报错',()=>{
 const input=fixture();input.supplierDirectory={name:'名录.xlsx',book:book('名录',['供应商名称','其他字段'],[])};
 assert.throws(()=>C.build(input),/名录.xlsx.*未找到包含 供应商名称、账期/);
 input.supplierDirectory.book=book('名录',['供应商名称','账期'],[]);
 X.utils.book_append_sheet(input.supplierDirectory.book,X.utils.aoa_to_sheet([['供应商名称','账期']]),'旧名录');
 assert.throws(()=>C.build(input),/名录.xlsx.*存在多个可用明细工作表/);
});

test('同供应商不同账期提示全部候选和来源，确认后填充；失效选择不能自动套用',()=>{
 const input=fixture({negTerm:'原手填'});addSupplierTerm(input,30);addSupplierTerm(input,60,{owner:'徐英'});addSupplierTerm(input,'月结30天',{owner:'操思敏'});addSupplierTerm(input,0,{owner:'孙立柱'});
 const before=JSON.stringify(input),first=C.build(input),problem=first.issues.find(q=>q.kind==='payment-terms');
 assert(problem);assert.equal(problem.resolved,false);assert.equal(negRow(first).账期.v,'原手填');assert.deepEqual(problem.choices.map(c=>c.label),['保留原账期','30天','60天','月结30天','0天']);
 const choice=problem.choices.find(c=>c.label==='60天');assert.match(problem.message,/票到60天：本次台账.xlsx \/ 对账明细-徐英1101 第 3 行/);
 let result=C.build(input,{[problem.id]:[choice.value]});assert.equal(negRow(result).账期.v,'票到60天');assert(result.issues.find(q=>q.id===problem.id).resolved);
 result=C.build(input,{[problem.id]:['keep']});assert.equal(negRow(result).账期.v,'原手填');assert(result.issues.find(q=>q.id===problem.id).resolved);
 assert.equal(JSON.stringify(input),before);
 input.ledger.book.Sheets['对账明细-徐英1101'].Q3.v=90;
 result=C.build(input,{[problem.id]:[choice.value]});assert(!result.issues.find(q=>q.id===problem.id).resolved);assert.equal(negRow(result).账期.v,'原手填');
});

test('供应商账期错误或公式无结果不能自动选取；有效候选经确认才使用',()=>{
 for(const term of [{t:'n',f:'A99'},{t:'e',f:'A99',v:23,w:'#REF!'}]){
  const input=fixture({negTerm:'原手填'});addSupplierTerm(input,term);addSupplierTerm(input,30,{owner:'徐英'});
  const result=C.build(input),problem=result.issues.find(q=>q.kind==='payment-terms');
  assert(problem&&!problem.resolved);assert.match(problem.message,/对账明细-李奇 第 2 行/);assert.equal(negRow(result).账期.v,'原手填');
  const selected=problem.choices.find(c=>c.label==='30天');
  assert.equal(negRow(C.build(input,{[problem.id]:[selected.value]})).账期.v,'票到30天');
 }
});

test('合并账期不能静默覆盖多行，必须提示取消合并或确认保留原值',()=>{
 const input=fixture({negTerm:'合并手填'});addSupplierTerm(input,30);
 const sheet=input.negotiated.book.Sheets['11月谈判付款主表'];sheet['!merges']=[{s:{r:1,c:16},e:{r:2,c:16}}];sheet['!ref']='A1:Q3';
 const before=JSON.stringify(input),result=C.build(input),problem=result.issues.find(q=>q.id.startsWith('payment-terms-merge:'));
 assert(problem&&!problem.resolved);assert.equal(negRow(result).账期.v,'合并手填');assert.equal(JSON.stringify(input),before);
});

test('谈判对接人依原列优先级，不从创建人或台账借值，未选中人员列原样保留',()=>{
 const priority=['对接人','跟单员','采购跟单员','创跟单员'];
 for(let i=0;i<=priority.length;i++){
  const owners=Object.fromEntries([...priority.slice(i).map((h,j)=>[h,'人员'+j]),['创建人','不能使用的创建人']]);
  const input=fixture({owners}),before=JSON.stringify(input),r=C.build(input),n=r.negotiated;
  assert.equal(negRow(r)['对接人'].v,i===priority.length?'':'人员0');
  for(const [h,v]of Object.entries(owners).slice(i===priority.length?0:1))assert.equal(negRow(r)[h].v,v,h);
  assert.equal(JSON.stringify(input),before);
 }
 const input=fixture({owners:{对接人:'',跟单员:'后备姓名'}}),r=C.build(input);assert.equal(negRow(r)['对接人'].v,'');assert.equal(negRow(r)['跟单员'].v,'后备姓名');
});

test('已按新表头导出的谈判付款再上传可识别，八列顺序稳定且不重复新增',()=>{
 const input=fixture({term:30,negTerm:'60天',owners:{采购跟单员:'谈判经办人'}}),first=C.build(input),n=first.negotiated;
 const out=X.utils.aoa_to_sheet([n.columnOrder.map(c=>n.headers[c]),...n.rows.map(row=>n.columnOrder.map(c=>row[c]))]);
 const uploaded=X.utils.book_new();X.utils.book_append_sheet(uploaded,out,'谈判付款');input.negotiated={book:uploaded,name:'最新付款节奏跟进.xlsx'};
 const before=JSON.stringify(input),second=C.build(input),again=second.negotiated;
 assert.deepEqual(again.columnOrder,again.headers.map((_,c)=>c));assert.deepEqual(again.headers.slice(0,8),FRONT);assert.equal(again.headers.length,n.headers.length);
 assert.deepEqual(again.rows[0].slice(0,8).map(c=>c.v),n.columnOrder.slice(0,8).map(c=>n.rows[0][c].v));
 assert.equal(negRow(second)['人工尾列'].v,'原手填后');assert.equal(JSON.stringify(input),before);
});

test('旧台账和谈判表的人工合同编号不抢付款OA，重上传同名尾列仍原样保留',()=>{
 const input=fixture({owners:{跟单员:'甲'}}),manual={t:'s',v:'MDST-CGHT20261001001',c:[{a:'人工',t:'真实采购合同'}]};
 for(const role of ['ledger','negotiated']){
  const b=input[role].book,s=b.Sheets[b.SheetNames[0]],c=X.utils.decode_range(s['!ref']).e.c+1;
  X.utils.sheet_add_aoa(s,[['合同编号'],[manual]],{origin:{r:0,c}});
 }
 const before=JSON.stringify(input),first=C.build(input),n=first.negotiated;
 assert.equal(normalRow(first)['合同编号'].v,normalId);assert.equal(n.rows[0][n.leadingColumns[3]].v,id);
 const tail=n.headers.findIndex((h,c)=>h==='合同编号'&&c!==n.leadingColumns[3]);assert(tail>=0);assert.deepEqual(n.rows[0][tail],manual);assert(!n.managedColumns.includes(tail));
 assert.equal(JSON.stringify(input),before);
 const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([n.columnOrder.map(c=>n.headers[c]),...n.rows.map(row=>n.columnOrder.map(c=>row[c]))]),'谈判付款');input.negotiated={book:b,name:'新表头.xlsx'};
 const second=C.build(input).negotiated,tailAfter=second.headers.findIndex((h,c)=>h==='合同编号'&&c!==3);
 assert.equal(second.rows[0][3].v,id);assert.equal(second.headers.filter(h=>h==='合同编号').length,2);assert.deepEqual(second.rows[0][tailAfter],manual);assert(!second.managedColumns.includes(tailAfter));
});

test('没有明确付款OA表头时合同编号可兼容付款来源，原有OA别名仍优先',()=>{
 for(const role of ['ledger','negotiated']){
  const input=fixture(),b=input[role].book,s=b.Sheets[b.SheetNames[0]],headers=X.utils.sheet_to_json(s,{header:1})[0],c=headers.indexOf('对公付款0A流程号');
  s[X.utils.encode_cell({r:0,c})].v='合同编号';const r=C.build(input);
  assert.equal(role==='ledger'?normalRow(r)['合同编号'].v:negRow(r)['合同编号'].v,role==='ledger'?normalId:id);
 }
});

test('多个人员别名首次与新表头重上传使用相同对接人，汇总不因改名改变归属',()=>{
 const input=fixture({owners:{跟单员:'甲',创跟单员:'乙'}}),first=C.build(input),n=first.negotiated;
 assert.equal(negRow(first)['对接人'].v,'甲');assert.equal(first.negotiatedSummaryRows[0][1].v,'甲');assert(!first.issues.some(q=>q.id.startsWith('summary-owner-header:')));
 const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([n.columnOrder.map(c=>n.headers[c]),...n.rows.map(row=>n.columnOrder.map(c=>row[c]))]),'谈判付款');input.negotiated={book:b,name:'再次上传.xlsx'};
 const second=C.build(input);assert.equal(negRow(second)['创跟单员'].v,'乙');assert.equal(second.negotiatedSummaryRows[0][1].v,'甲');assert(!second.issues.some(q=>q.id.startsWith('summary-owner-header:')));
});

test('申请汇总合同号兼容与流程编码优先级不受新合同编号输出影响',()=>{
 for(const scenario of ['old-contract','new-flow','blank-flow']){
  const input=fixture(),ledger=input.ledger.book.Sheets[input.ledger.book.SheetNames[0]],rows=X.utils.sheet_to_json(ledger,{header:1}),other=rows[1].slice();
  other[LH.indexOf('对公付款0A流程号')]='MDST-DGFK20261001003';X.utils.sheet_add_aoa(ledger,[other],{origin:-1});
  const headers=['申请日期','供应商全称','付款主体','本次申请付款金额','付款分类','合同号','合同编号',...(scenario==='old-contract'?[]:['流程编码'])];
  input.applications.book=book('付款申请汇总',headers,[{'申请日期':'2026-10-15','供应商全称':'合成正常供应商','付款主体':'迈德斯特','本次申请付款金额':100,'付款分类':'正常付款','合同号':scenario==='new-flow'?'MDST-DGFK20261001003':normalId,'合同编号':'MDST-DGFK20261001003','流程编码':scenario==='blank-flow'?'':normalId}]);
  const r=C.build(input),status=Object.fromEntries(r.normalRows.map(row=>[row[r.normalHeaders.indexOf('合同编号')].v,row[r.normalHeaders.indexOf('是否提交付款申请单')].v]));
  assert.equal(status[normalId],scenario==='blank-flow'?'未申请':'已提交',scenario);assert.equal(status['MDST-DGFK20261001003'],'未申请',scenario);
 }
});
