const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-check-core.js');
const ph=['单据编号','OA备货流程号','事业部','运营','供应商','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭'];
const fh=['事业部','销售分渠道','运营','OA备货流程号','供应商简称','物料编码','采购订单号','未交付数量','已发货数量'];
function source(rows,kind,changes={}){
 const book=X.utils.book_new();
 if(kind==='po')X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([ph,...rows]),'Sheet1');
 else for(const person of ['徐英','操思敏','邢芳芳','李奇'])X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([fh,...(person==='徐英'?rows:[])]),person);
 return {book,filename:kind+'.xlsx',...changes};
}
const po=(id='CGDD1',q=5,s='甲有限公司',code='001',closed='未关闭',bizClosed='正常',division='国内事业部',owner='运营甲',orderQty=10,receivedQty=5,oa='MDST-WCBH20260101001')=>[id,oa,division,owner,s,code,orderQty,receivedQty,q,closed,bizClosed];
const fu=(id='CGDD1',q=5,s='甲',code='001',division='国内事业部',channel='国内事业部',owner='运营甲',shipped=5,oa='MDST-WCBH20260101001')=>[division,channel,owner,oa,s,code,id,q,shipped];
const build=(p,f,extra={})=>C.build({purchase:source(p,'po'),fulfillment:source(f,'f'),...extra});
const makeBook=(headers,rows,filename='维度.xlsx')=>{const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...rows]),'Sheet1');return {book,filename};};

test('汇总按事业部＋销售分渠道＋OA号＋供应商＋物料编码分组，按五条原则生成单号级换行调整建议且不含单元格坐标',()=>{
 const r=build(
  [po('CGDD1',4,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,6,'MDST-WCBH20260101001'),
   po('CGDD2',8,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',12,4,'MDST-WCBH20260101002'),
   po('CGDD3',30,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',50,20,'MDST-WCBH20260101003'),
   po('CGDD4',70,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',90,20,'MDST-WCBH20260101003')],
  [fu('CGDD1',7,'甲','001','国内事业部','国内事业部','运营甲',3,'MDST-WCBH20260101001'),
   fu('CGDD2',5,'甲','001','国内事业部','国内事业部','运营甲',7,'MDST-WCBH20260101002'),
   fu('CGDD3+CGDD4',60,'甲','002','国内事业部','国内事业部','运营甲',40,'MDST-WCBH20260101003')]
 );
 assert.equal(r.summaryRecords.length,3,'不同OA备货号在汇总表分开统计');
 const g1=r.records.find(x=>x.poIds.includes('CGDD1')),g2=r.records.find(x=>x.poIds.includes('CGDD2')),g3=r.records.find(x=>x.poIds.includes('CGDD3'));
 // 原则1：履约 > 金蝶剩余 => 添加差异数量
 assert.equal(g1.status,'数量差异');assert.equal(g1.difference,3);assert.equal(g1.targetRemaining,7);
 assert.equal(g1.action,'CGDD1-001-剩余入库4-添加3（调整到7）');
 // 原则2&3：履约 < 金蝶剩余 => 需整单关闭并新建采购订单，履约表建议更新为新增采购订单号
 assert.equal(g2.status,'数量差异');assert.equal(g2.difference,-3);assert.equal(g2.targetRemaining,5);
 assert.equal(g2.action,'CGDD2-001-剩余入库8-调整到5（需整单关闭CGDD2并新建采购订单，新建数量5）');
 assert.equal(g2.fulfillmentAction,'CGDD2-001-更新为新增采购订单号');
 // 原则4&5：多单拆分到具体采购订单号且每条自动换行
 assert.deepEqual(g3.action.split('\n'),[
  'CGDD3-002-剩余入库30-调整到0（整单关闭CGDD3，无需新建采购订单）',
  'CGDD4-002-剩余入库70-调整到60（需整单关闭CGDD4并新建采购订单，新建数量60）'
 ]);
 const poCol=C.ORDER_DETAIL.indexOf('单据编号'),actCol=C.ORDER_DETAIL.indexOf('调整金蝶建议');
 assert.equal(g1.orderTargets.get('CGDD1'),7);
 assert.equal(g2.orderTargets.get('CGDD2'),5);
 assert.equal(g3.orderTargets.get('CGDD3'),0);
 assert.equal(g3.orderTargets.get('CGDD4'),60);
 assert.match(r.orderDetail.find(row=>row[poCol]==='CGDD4')[actCol],/^CGDD4-002-剩余入库70-调整到60/);
 assert.equal(g1.merchandiser,'徐英');
 // 空白数量不提示单元格坐标，且建议履约表动作逐单提示删除
 const blank=build(
  [po('CGDD012015','','甲有限公司','1015010069','未关闭','正常'),
   po('CGDD013725','','甲有限公司','1015010069','未关闭','正常')],
  [fu('CGDD012015+CGDD013725',5,'甲','1015010069')]
 );
 assert.doesNotMatch(blank.records[0].action,/[A-Z]+\d+：/);
 assert.match(blank.records[0].action,/CGDD012015-1015010069-剩余入库空-数量为空，未按零处理/);
 assert.deepEqual(blank.records[0].fulfillmentAction.split('\n'),[
  'CGDD012015-1015010069-删除',
  'CGDD013725-1015010069-删除'
 ]);
 // 多单调小时调至0的单号建议删除，调至非0的新建单号建议更新为新增采购订单号
 assert.deepEqual(g3.fulfillmentAction.split('\n'),[
  'CGDD3-002-删除',
  'CGDD4-002-更新为新增采购订单号'
 ]);
});

test('同一采购订单含多物料且其中一个物料调少：整单关闭新建并提醒同单其他物料剩余入库，履约表同步建议更新为新增采购订单号',()=>{
 const r=build(
  [po('CGDD500',100,'甲有限公司','M1','未关闭','正常','国内事业部','甲',120,20,'MDST-OA500'),
   po('CGDD500',50,'甲有限公司','M2','未关闭','正常','国内事业部','甲',80,30,'MDST-OA500'),
   po('CGDD500',0,'甲有限公司','M3','已关闭','业务关闭','国内事业部','甲',40,40,'MDST-OA500')],
  [fu('CGDD500',60,'甲','M1','国内事业部','国内事业部','甲',20,'MDST-OA500'),
   fu('CGDD500',50,'甲','M2','国内事业部','国内事业部','甲',30,'MDST-OA500')]
 );
 const m1=r.records.find(x=>x.code==='M1'),m2=r.records.find(x=>x.code==='M2');
 assert.deepEqual(m1.action.split('\n'),[
  'CGDD500-M1-剩余入库100-调整到60（需整单关闭CGDD500并新建采购订单，新建数量60）',
  '同单其他物料一并转入新单：CGDD500-M2-剩余入库50（新建数量50）'
 ]);
 assert.equal(m1.fulfillmentAction,'CGDD500-M1-更新为新增采购订单号');
 assert.equal(m2.status,'一致');
 assert.equal(m2.action,'同单CGDD500因物料M1调少需整单关闭：CGDD500-M2-剩余入库50-转入新建采购订单（新建数量50）');
 assert.equal(m2.fulfillmentAction,'CGDD500-M2-更新为新增采购订单号');
 assert.equal(r.detail.length,2,'同单受牵连的其他物料也会进入差异明细，避免漏改履约表订单号');
});

test('多采购订单号合并在一个单元格：逐单校准已入库完毕（已关闭／未关闭待关单）与在途，即使合计数一致也纳入校准明细',()=>{
 const r=build(
  [po('CGDD1',0,'甲有限公司','001','已关闭','业务关闭','国内事业部','甲',100,100,'MDST-WCBH20260101001'),
   po('CGDD2',0,'甲有限公司','001','未关闭','正常','国内事业部','甲',50,50,'MDST-WCBH20260101001'),
   po('CGDD3',20,'甲有限公司','001','未关闭','正常','国内事业部','甲',80,60,'MDST-WCBH20260101001')],
  [fu('CGDD1+CGDD2+CGDD3',20,'甲','001','国内事业部','国内事业部','甲',210,'MDST-WCBH20260101001')]
 );
 assert.equal(r.records.length,1);
 const rec=r.records[0];
 assert.equal(rec.status,'一致');
 assert.equal(rec.poCal.category,'含未关闭待关单');
 assert.equal(rec.needsCalibration,true);
 assert.match(rec.poCal.text,/合并3单/);
 assert.match(rec.poCal.text,/已入库完毕\(已关闭\)1单\[CGDD1\]/);
 assert.match(rec.poCal.text,/已入库完毕\(未关闭待关单\)1单\[CGDD2\]/);
 assert.match(rec.poCal.text,/在途1单\[CGDD3\(剩20\)\]/);
 assert.equal(r.detail.length,1,'数量一致但需校准单号状态的记录也会进入差异明细');
 const poCol=C.ORDER_DETAIL.indexOf('单据编号'),receiptCol=C.ORDER_DETAIL.indexOf('单据入库状态');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD1')[receiptCol],'已入库完毕（已关闭）');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD2')[receiptCol],'已入库完毕（未关闭待关单）');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD3')[receiptCol],'在途未完（剩20）');
});

test('OA号校准：精准识别OA号一致、金蝶缺OA号、履约缺OA号与OA号不一致',()=>{
 const r=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101001'),
   po('CGDD2',5,'甲有限公司','002','未关闭','正常','国内事业部','甲',10,5,''),
   po('CGDD3',5,'甲有限公司','003','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101003'),
   po('CGDD4',5,'甲有限公司','004','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101099')],
  [fu('CGDD1',5,'甲','001','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101001'),
   fu('CGDD2',5,'甲','002','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101002'),
   fu('CGDD3',5,'甲','003','国内事业部','国内事业部','甲',5,''),
   fu('CGDD4',5,'甲','004','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101004')]
 );
 const byCode=code=>r.records.find(x=>x.code===code);
 assert.equal(byCode('001').oaCal.category,'OA号一致');assert.equal(byCode('001').needsCalibration,false);
 assert.equal(byCode('002').oaCal.category,'金蝶缺OA号');assert.match(byCode('002').oaCal.text,/MDST-WCBH20260101002/);
 assert.equal(byCode('003').oaCal.category,'履约缺OA号');assert.match(byCode('003').oaCal.text,/MDST-WCBH20260101003/);
 assert.equal(byCode('004').oaCal.category,'OA号不一致');assert.match(byCode('004').oaCal.text,/履约多出\[MDST-WCBH20260101004\]/);assert.match(byCode('004').oaCal.text,/金蝶多出\[MDST-WCBH20260101099\]/);
 assert.equal(r.stats.oaCalibrationCount,3);
 assert.equal(r.detail.length,3,'OA待校准项均进入差异明细');
});

test('邢芳芳无采购订单号列时自动以QA备货流程号（OA号）为基准匹配，单号未命中时用OA反查线索',()=>{
 const p=source([
  po('CGDD10',5,'甲有限公司','002','未关闭','正常','销售部-工厂','无',12,7,'MDST-WCBH20260918001'),
  po('CGDD20',8,'甲有限公司','003','未关闭','正常','国内事业部','甲',10,2,'MDST-WCBH20260918002')
 ],'po');
 const f=source([fu('CGDD9999',8,'甲','003','国内事业部','国内事业部','甲',2,'MDST-WCBH20260918002')],'f');
 f.book.Sheets.邢芳芳=X.utils.aoa_to_sheet([['QA备货流程号','供应商简称','物料编码','事业部','销售分渠道','未交付数量'],['MDST-WCBH20260918001','甲','002','销售部-工厂','销售部-工厂',6]]);
 const r=C.build({purchase:p,fulfillment:f});
 const xing=r.records.find(x=>x.code==='002');
 assert.equal(xing.merchandiser,'邢芳芳');
 assert.equal(xing.matchMode,'按OA备货号');
 assert.equal(xing.status,'数量差异');
 assert.equal(xing.difference,1);
 assert.equal(xing.targetRemaining,6);
 assert.equal(xing.action,'CGDD10-002-剩余入库5-添加1（调整到6）');
 const hintRec=r.records.find(x=>x.code==='003'&&x.status==='仅履约');
 assert.match(hintRec.action,/同OA备货流程号在金蝶查到单据：CGDD20/);
});

test('金蝶四态口径：未关闭两态均取剩余入库，已关闭两态未交付均按 0 计',()=>{
 const r=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5,'MDST-OA1'),
   po('CGDD2',3,'甲有限公司','002','未关闭','业务关闭','国内事业部','甲',10,7,'MDST-OA2'),
   po('CGDD3',99,'甲有限公司','003','已关闭','正常','国内事业部','甲',100,1,'MDST-OA3'),
   po('CGDD4',88,'甲有限公司','004','已关闭','业务关闭','国内事业部','甲',100,12,'MDST-OA4'),
   po('CGDD5',77,'甲有限公司','005','已关闭','正常','国内事业部','甲',100,23,'MDST-OA5')],
  [fu('CGDD1',5,'甲','001','国内事业部','国内事业部','甲',5,'MDST-OA1'),
   fu('CGDD2',3,'甲','002','国内事业部','国内事业部','甲',7,'MDST-OA2'),
   fu('CGDD3',0,'甲','003','国内事业部','国内事业部','甲',1,'MDST-OA3'),
   fu('CGDD4',4,'甲','004','国内事业部','国内事业部','甲',12,'MDST-OA4'),
   fu('CGDD5',2,'甲','005','国内事业部','国内事业部','甲',23,'MDST-OA5')]
 );
 const byCode=code=>r.records.find(x=>x.code===code);
 assert.equal(byCode('001').status,'一致');assert.equal(byCode('001').pqty,5);
 assert.equal(byCode('002').status,'一致');assert.equal(byCode('002').pqty,3);
 assert.equal(byCode('003').status,'一致');assert.equal(byCode('003').pqty,0);assert.equal(byCode('003').difference,0);
 assert.equal(byCode('004').status,'已关闭异常');assert.equal(byCode('004').pqty,0);assert.equal(byCode('004').difference,4);assert.equal(byCode('004').targetRemaining,4);
 assert.equal(byCode('005').status,'已关闭异常');assert.equal(byCode('005').pqty,0);assert.equal(byCode('005').difference,2);assert.equal(byCode('005').targetRemaining,2);
 assert.equal(r.stats.stateCounts['未关闭+正常'],1);
 assert.equal(r.stats.stateCounts['未关闭+业务关闭'],1);
 assert.equal(r.stats.stateCounts['已关闭+正常'],2);
 assert.equal(r.stats.stateCounts['已关闭+业务关闭'],1);
});

test('商品维度表、花名册与分渠道表映射两边归属与产品线／系列，重叠单号入待核对不分摊',()=>{
 const product=makeBook(['物料编码','销售产品线','销售系列','SKU','金蝶名称'],[['001','护理线','电动床系列','SKU-001','护理床']],'商品维度表.xlsx');
 const roster=makeBook(['姓名','一级部门'],[['张三','海外事业一部']],'花名册.xlsx');
 const channels=makeBook(['运营','销售分渠道','事业部'],[['张三','海外事业一部*欧盟组','海外事业一部']],'分渠道表.xlsx');
 const r=build(
  [po('CGDD1',3,'甲有限公司','001','未关闭','正常','旧事业部','张三',10,7,'MDST-OA1'),
   po('CGDD2',7,'甲有限公司','001','未关闭','正常','旧事业部','张三',10,3,'MDST-OA1')],
  [fu('CGDD1+CGDD2',10,'甲','001','旧事业部','旧渠道','张三',10,'MDST-OA1')],
  {product,roster,channels}
 );
 assert.equal(r.records[0].status,'一致');
 assert.equal(r.records[0].channel,'海外事业一部*欧盟组');
 assert.equal(r.records[0].productLine,'护理线');
 assert.equal(r.records[0].series,'电动床系列');
 const overlap=build(
  [po('CGDD1',3,'甲有限公司','001'),po('CGDD2',7,'甲有限公司','001')],
  [fu('CGDD1+CGDD2',10,'甲','001'),fu('CGDD1',3,'甲','001')]
 );
 assert(overlap.records.every(x=>x.status==='待核对'));
 assert(overlap.records.filter(x=>x.fulfillment.length).every(x=>x.pqty===null));
});

test('公式重算不改原表缓存，空单号且空OA、未知关闭／业务关闭、供应商名录冲突均严格校验',()=>{
 const p=source([po('CGDD1',12,'甲有限公司','001','未关闭','正常','国内事业部','甲',12,0,'MDST-OA1')],'po');
 const f=source([fu('CGDD1',0,'甲','001','国内事业部','国内事业部','甲',0,'MDST-OA1')],'f'),s=f.book.Sheets.徐英;
 s.H2={t:'n',f:'SUBTOTAL(109,J2:J3)',v:0};s.J2={t:'n',v:5};s.J3={t:'n',v:7};s.K2={t:'e',f:'#REF!',v:23};s['!rows']=[{},{hidden:true},{hidden:true}];s['!autofilter']={ref:'A1:K3',filterColumn:[{}]};s['!ref']='A1:K3';
 const r=C.build({purchase:p,fulfillment:f});assert.equal(r.records[0].status,'一致');assert.equal(r.records[0].fqty,12);assert.equal(s.H2.v,0);
 const bad=build([po('CGDD2',8,'乙有限公司','002','','异常态')],[fu('','4','乙','002','国内事业部','国内事业部','甲',0,'历史订单')]);
 assert(bad.records.some(x=>x.status==='待核对'&&x.action.includes('关闭状态')));
 assert(bad.records.some(x=>x.status==='待核对'&&x.action.includes('业务关闭')));
 assert(bad.records.some(x=>x.status==='待核对'&&x.action.includes('OA备货流程号')));
 const dir=makeBook(['供应商名称','供应商简称'],[['甲有限公司','同简称'],['乙有限公司','同简称']],'名录.xlsx');
 assert.equal(C.supplierDirectory(dir).warnings.length,1);
 assert.throws(()=>C.number('474套左右'),/明确数值/);assert.equal(C.number('1,245'),1245);
});
module.exports={source,po,fu,makeBook};
