const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-check-core.js');
const ph=['单据编号','事业部','运营','供应商','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭'];
const fh=['事业部','销售分渠道','运营','供应商简称','物料编码','采购订单号','未交付数量','已发货数量'];
function source(rows,kind,changes={}){
 const book=X.utils.book_new();
 if(kind==='po')X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([ph,...rows]),'Sheet1');
 else for(const person of ['徐英','操思敏','邢芳芳','李奇'])X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([fh,...(person==='徐英'?rows:[])]),person);
 return {book,filename:kind+'.xlsx',...changes};
}
const po=(id='CGDD1',q=5,s='甲有限公司',code='001',closed='未关闭',bizClosed='正常',division='国内事业部',owner='运营甲',orderQty=10,receivedQty=5)=>[id,division,owner,s,code,orderQty,receivedQty,q,closed,bizClosed];
const fu=(id='CGDD1',q=5,s='甲',code='001',division='国内事业部',channel='国内事业部',owner='运营甲',shipped=5)=>[division,channel,owner,s,code,id,q,shipped];
const build=(p,f,extra={})=>C.build({purchase:source(p,'po'),fulfillment:source(f,'f'),...extra});
const makeBook=(headers,rows,filename='维度.xlsx')=>{const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...rows]),'Sheet1');return {book,filename};};

test('按事业部＋销售分渠道＋供应商＋物料编码汇总比对，不同渠道不互相抵消，前导零保留',()=>{
 const r=build(
  [po('CGDD1',4,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,6),
   po('CGDD2',6,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,4),
   po('CGDD3',8,'甲有限公司','001','未关闭','正常','海外事业二部','运营乙',8,0)],
  [fu('CGDD1+CGDD2',12,'甲','001','国内事业部','国内事业部','运营甲'),
   fu('CGDD3',6,'甲','001','海外事业二部','海外事业二部','运营乙')]
 );
 assert.equal(r.records.length,2);
 assert.deepEqual(r.records.map(x=>x.status),['数量差异','数量差异']);
 const domestic=r.records.find(x=>x.division==='国内事业部'),overseas2=r.records.find(x=>x.division==='海外事业二部');
 assert.equal(domestic.pqty,10);assert.equal(domestic.fqty,12);assert.equal(domestic.difference,2);assert.equal(domestic.code,'001');
 assert.equal(overseas2.pqty,8);assert.equal(overseas2.fqty,6);assert.equal(overseas2.difference,-2);
 assert.equal(r.orderDetail.length,3);
});

test('金蝶四态口径：未关闭两态均取剩余入库，已关闭两态未交付均按 0 计',()=>{
 const r=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5),
   po('CGDD2',3,'甲有限公司','002','未关闭','业务关闭','国内事业部','甲',10,7),
   po('CGDD3',99,'甲有限公司','003','已关闭','正常','国内事业部','甲',100,1),
   po('CGDD4',88,'甲有限公司','004','已关闭','业务关闭','国内事业部','甲',100,12),
   po('CGDD5',77,'甲有限公司','005','已关闭','正常','国内事业部','甲',100,23)],
  [fu('CGDD1',5,'甲','001'),
   fu('CGDD2',3,'甲','002'),
   fu('CGDD3',0,'甲','003'),
   fu('CGDD4',4,'甲','004'),
   fu('CGDD5',2,'甲','005')]
 );
 const byCode=code=>r.records.find(x=>x.code===code);
 assert.equal(byCode('001').status,'一致');assert.equal(byCode('001').pqty,5);
 assert.equal(byCode('002').status,'一致');assert.equal(byCode('002').pqty,3);assert.match(byCode('002').stateDist,/未关闭\+业务关闭\(1\)/);
 assert.equal(byCode('003').status,'一致');assert.equal(byCode('003').pqty,0);assert.equal(byCode('003').difference,0);
 assert.equal(byCode('004').status,'已关闭异常');assert.equal(byCode('004').pqty,0);assert.equal(byCode('004').difference,4);
 assert.equal(byCode('005').status,'已关闭异常');assert.equal(byCode('005').pqty,0);assert.equal(byCode('005').difference,2);
 assert.equal(r.stats.stateCounts['未关闭+正常'],1);
 assert.equal(r.stats.stateCounts['未关闭+业务关闭'],1);
 assert.equal(r.stats.stateCounts['已关闭+正常'],2);
 assert.equal(r.stats.stateCounts['已关闭+业务关闭'],1);
 const closedNormalOrder=r.orderDetail.find(row=>row[1]==='CGDD5');
 assert.equal(closedNormalOrder[4],'已关闭+正常');assert.equal(closedNormalOrder[17],0);
 assert.match(closedNormalOrder[20],/采购数量≠订单数量/);
});

test('商品维度表按物料编码匹配销售产品线与销售系列，并支持花名册与分渠道表映射两边事业部／销售分渠道',()=>{
 const product=makeBook(['物料编码','销售产品线','销售系列','SKU','金蝶名称'],[['001','护理线','电动床系列','SKU-001','护理床']],'商品维度表.xlsx');
 const roster=makeBook(['姓名','一级部门'],[['张三','海外事业一部'],['李四','全球招商事业部']],'花名册.xlsx');
 const channels=makeBook(['运营','销售分渠道','事业部'],[['张三','海外事业一部*欧洲部*亚马逊欧盟组','海外事业一部']],'分渠道表.xlsx');
 const r=build(
  [po('CGDD1',10,'甲有限公司','001','未关闭','正常','旧事业部','张三',20,10),
   po('CGDD2',5,'甲有限公司','001','未关闭','正常','全球招商部','李四',10,5)],
  [fu('CGDD1',10,'甲','001','旧事业部','旧渠道','张三'),
   fu('CGDD2',4,'甲','001','全球招商部','旧渠道','李四')],
  {product,roster,channels}
 );
 assert.equal(r.records.length,2);
 const eu=r.records.find(x=>x.channel==='海外事业一部*欧洲部*亚马逊欧盟组');
 const global=r.records.find(x=>x.division==='全球招商事业部');
 assert.equal(eu.status,'一致');assert.equal(eu.productLine,'护理线');assert.equal(eu.series,'电动床系列');assert.equal(eu.sku,'SKU-001');
 assert.equal(global.status,'数量差异');assert.equal(global.channel,'全球招商事业部');assert.equal(global.difference,-1);
});

test('邢芳芳无采购订单号列仍可正常按维度比对，纵向合并数量只算首行',()=>{
 const p=source([po('CGDD1',6,'甲有限公司','001','未关闭','正常','国内事业部','运营甲'),po('CGDD2',5,'甲有限公司','002','未关闭','正常','销售部-工厂','无')],'po');
 const f=source([],'f');f.book.SheetNames[0]='徐英1117';delete f.book.Sheets.徐英;
 const s=X.utils.aoa_to_sheet([['未交付数量','供应商名称','物料编码','单据编号','事业部','销售分渠道'],[6,'甲','001','CGDD1','国内事业部','国内事业部'],[null,'甲','001','CGDD1','国内事业部','国内事业部']]);
 s['!merges']=[{s:{r:1,c:0},e:{r:2,c:0}}];f.book.Sheets.徐英1117=s;
 f.book.Sheets.邢芳芳=X.utils.aoa_to_sheet([['供应商简称','物料编码','事业部','销售分渠道','未交付数量'],['甲','002','销售部-工厂','销售部-工厂',5]]);
 const r=C.build({purchase:p,fulfillment:f});
 assert.equal(r.fulfillmentRows.length,3);
 assert.equal(r.records.every(x=>x.status==='一致'),true);
 assert.equal(r.records.find(x=>x.code==='002').fqty,5);
});

test('仅重算所需公式，忽略辅助REF错误与筛选隐藏，原公式缓存不变',()=>{
 const p=source([po('CGDD1',12)],'po'),f=source([fu('CGDD1',0)],'f'),s=f.book.Sheets.徐英;
 s.G2={t:'n',f:'SUBTOTAL(109,I2:I3)',v:0};s.I2={t:'n',v:5};s.I3={t:'n',v:7};s.J2={t:'e',f:'#REF!',v:23};s['!rows']=[{},{hidden:true},{hidden:true}];s['!autofilter']={ref:'A1:J3',filterColumn:[{}]};s['!ref']='A1:J3';
 const r=C.build({purchase:p,fulfillment:f});assert.equal(r.records[0].status,'一致');assert.equal(r.records[0].fqty,12);assert.equal(s.G2.v,0);assert.equal(s.G2.f,'SUBTOTAL(109,I2:I3)');
 s.G2.f='UNKNOWN(I2)';const fail=C.build({purchase:p,fulfillment:f});assert.equal(fail.records[0].status,'待核对');assert.match(fail.records[0].action,/UNKNOWN/);
});

test('单边、空物料编码（如大合同 /）、未知关闭状态与业务关闭、空白数量不猜零',()=>{
 const r=build(
  [po('CGDD1',0,'甲有限公司','001','未关闭','正常'),
   po('CGDD2',8,'乙有限公司','002','','正常'),
   po('CGDD3',8,'乙有限公司','003','未关闭','异常态'),
   po('CGDD4','','甲有限公司','004','未关闭','正常')],
  [fu('CGDD5',0,'甲','005'),
   fu('/' ,10,'甲','/')]
 );
 assert(r.records.some(x=>x.status==='仅采购'&&x.pqty===0&&x.fqty===null));
 assert(r.records.some(x=>x.status==='仅履约'&&x.pqty===null&&x.fqty===0));
 assert(r.records.some(x=>x.status==='待核对'&&x.action.includes('关闭状态')));
 assert(r.records.some(x=>x.status==='待核对'&&x.action.includes('业务关闭')));
 assert(r.records.some(x=>x.status==='待核对'&&x.action.includes('数量为空')));
 assert(r.records.some(x=>x.status==='待核对'&&x.action.includes('物料编码为空')));
});

test('供应商名录优先，同简称不合并，冲突时人工确认生效，原表对象不被改动',()=>{
 const directory=makeBook(['供应商名称','供应商简称'],[['甲有限公司','同简称'],['乙有限公司','同简称'],['丙有限公司','丙供']],'供应商名录.xlsx');
 const p=source([po('CGDD1',3,'甲有限公司','001'),po('CGDD2',2,'乙有限公司','001'),po('CGDD3',4,'丙有限公司','002')],'po');
 const f=source([fu('CGDD1',3,'甲有限公司','001'),fu('CGDD2',2,'乙有限公司','001'),fu('CGDD3',5,'丙有限公司','002')],'f');
 const before=JSON.stringify([p,f]);
 const r=C.build({purchase:p,fulfillment:f,directory});
 assert.equal(JSON.stringify([p,f]),before);
 assert.equal(r.records.length,3);
 assert.equal(r.directoryWarnings.length,1);
 assert.equal(r.records.find(x=>x.code==='002').supplierName,'丙供');
 assert.equal(r.detail[0][3],'丙供');assert.equal(r.detail[0][4],'丙供');
 const conflict=build([po('CGDD1',3,'甲公司'),po('CGDD2',4,'乙公司')],[fu('CGDD1',3,'某简称'),fu('CGDD2',4,'某简称')]);
 assert.equal(conflict.choices.length,1);
 const fixed=build([po('CGDD1',3,'甲公司'),po('CGDD2',4,'乙公司')],[fu('CGDD1',3,'某简称'),fu('CGDD2',4,'某简称')],{decisions:{'某简称':'甲公司'}});
 assert.equal(fixed.choices.length,0);
});

test('历史纯已关闭且无履约对应的采购订单不产生仅采购噪声，且小数精度和合计行过滤正常',()=>{
 const p=source([po('CGDD1',0.1,'甲有限公司','001'),po('CGDD2',0.2,'甲有限公司','001'),po('CGDD9',0,'历史公司','999','已关闭','业务关闭'),['','','','合计','','','',0.3,'','']],'po');
 const f=source([fu('CGDD1',0.3,'甲','001')],'f');
 X.utils.book_append_sheet(f.book,X.utils.aoa_to_sheet([fh,fu('CGDD1',999,'甲','001')]),'孙立柱');
 const r=C.build({purchase:p,fulfillment:f});
 assert.equal(r.stats.purchase,3);assert.equal(r.stats.fulfillment,1);
 assert.equal(r.records.length,1);assert.equal(r.records[0].status,'一致');assert.equal(r.records[0].difference,0);
 assert.throws(()=>C.number('474套左右'),/明确数值/);assert.equal(C.number('1,245'),1245);assert.throws(()=>C.number(''),/为空/);
});

test('缺必要表头、多张同人员来源、名录异常显式报错',()=>{
 const p=source([po()],'po'),f=source([fu()],'f');p.book.Sheets.Sheet1.D1.v='其他';
 assert.throws(()=>C.build({purchase:p,fulfillment:f}),/表头缺失/);
 X.utils.book_append_sheet(f.book,X.utils.aoa_to_sheet([fh]),'徐英1117');
 assert.throws(()=>C.build({purchase:source([po()],'po'),fulfillment:f}),/多张/);
 assert.throws(()=>C.supplierDirectory(makeBook(['其他','供应商简称'],[['甲','简称']],'名录.xlsx')),/找不到/);
});
module.exports={source,po,fu,makeBook};
