const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../internal-statement-core.js');
const headers=['供应商','采购组织','单据编号','业务日期','物料编码','物料名称','计价数量','含税单价','价税合计','金额','备注'];
const row=(overrides={})=>Object.assign({供应商:'供应商甲',采购组织:'采购组织甲',单据编号:'CGRK001',业务日期:'2026/6/30',物料编码:'00123',物料名称:'测试物料',计价数量:2,含税单价:0.1695,价税合计:0.34,金额:0.3,备注:'原备注'},overrides);
function book(rows,hs=headers){const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([hs,...rows.map(r=>hs.map(h=>r[h]??''))]),'Sheet1');return b;}
const file=(kind,book,fileName=kind==='receipt'?'采购入库.xlsx':'采购退料.xlsx')=>({kind,book,fileName});
const parse=(book,kind='receipt',fileName)=>C.parse([file(kind,book,fileName)]);
function renameHeader(b,from,to){for(const cell of Object.values(b.Sheets.Sheet1))if(cell?.v===from)cell.v=to;return b;}

test('按采购组织供应商月份隔离，同编码同单价精确合计，备注去重且保留来源与前导零',()=>{
 const b=book([row(),row({计价数量:3,价税合计:0.51,备注:'另一备注'}),row({计价数量:1,价税合计:0.17}),row({含税单价:0.2,价税合计:0.4}),row({采购组织:'采购组织乙'}),row({供应商:'供应商乙'}),row({业务日期:'2026/7/1'})]);
 const before=JSON.stringify(b),r=parse(b);assert.equal(r.count,7);assert.equal(r.groups.length,4);assert.equal(r.groups[0].items.length,2);const i=r.groups[0].items[0];assert.equal(i.code,'00123');assert.equal(i.quantity,'6');assert.equal(i.price,'0.1695');assert.equal(i.amount,'102');assert.equal(i.note,'原备注\n另一备注');
 assert.deepEqual(i.sources,[2,3,4].map(row=>({fileName:'采购入库.xlsx',kind:'receipt',sheet:'Sheet1',row})));assert.equal(JSON.stringify(b),before);
});
test('金额取明细价税合计，不按显示单价重算；保留零值和高精度数量单价',()=>{
 const r=C.parse([file('receipt',book([row({计价数量:8,价税合计:1.36}),row({计价数量:0,价税合计:0})])),file('return',book([row({计价数量:1,价税合计:0.17})]))]);
 assert.equal(r.quantity,'7');assert.equal(r.amount,'119');assert.equal(r.count,3);
 assert.equal(C.amountText(C.decimal('(1,234.56)','金额',2)),'-1234.56');assert.equal(C.decimalText(C.decimal('1.00000001')),'1.00000001');
});
test('显示为同一两位单价的原始价格仍分别成行',()=>{
 const r=parse(book([row({含税单价:0.1695}),row({含税单价:0.17})]));
 assert.equal(r.groups[0].items.length,2);assert.deepEqual(r.groups[0].items.map(i=>i.price),['0.1695','0.17']);assert.equal(r.amount,'68');
});
test('按表头读取不同位置，日期带时间和1904纪元正确，合计行不重复计入',()=>{
 const b=book([row({业务日期:'2026/6/30 12:30:00'}),{供应商:'合计',计价数量:2,价税合计:0.34}]);const a=X.utils.sheet_to_json(b.Sheets.Sheet1,{header:1}).map(r=>r.reverse());b.Sheets.Sheet1=X.utils.aoa_to_sheet(a);assert.equal(parse(b).groups[0].month,'2026-06');
 const n=book([row({业务日期:44860})]);n.Workbook={WBProps:{date1904:true}};assert.equal(parse(n).groups[0].month,'2026-10');
});
test('空值、异常、无缓存公式和合计差异明确阻止，不静默丢行或转零',()=>{
 for(const h of ['供应商','采购组织','计价数量','价税合计','物料编码','单据编号'])assert.throws(()=>parse(book([row({[h]:''})])),/为空或异常/);
 for(const v of ['待定','12abc','1.234'])assert.throws(()=>parse(book([row({价税合计:v})])),/有效数值|小数/);
 assert.throws(()=>parse(book([row({业务日期:'2026/2/30'})])),/日期无法识别/);
 assert.throws(()=>parse(book([row(),{供应商:'合计',计价数量:3,价税合计:0.34}])),/计价数量合计不一致/);
 const b=book([row()]);b.Sheets.Sheet1.I2={t:'n',f:'A100'};assert.throws(()=>parse(b),/为空或异常|公式/);
});
test('同编码不同名称完整保留并提示，标识不安全数字不猜测',()=>{
 const r=parse(book([row(),row({物料名称:'另一个名称'})]));assert.equal(r.groups[0].items[0].name,'测试物料\n另一个名称');assert.equal(r.warnings.length,1);
 assert.throws(()=>parse(book([row({物料编码:123.4})])),/完整整数/);
});
test('各对账月份默认次月10日，支持跨年及闰年，不依赖今天',()=>{
 for(const [month,expected]of [['2026-06','2026-07-10'],['2026-11','2026-12-10'],['2026-12','2027-01-10'],['2024-02','2024-03-10'],['2026-02','2026-03-10']])assert.equal(C.defaults(month).reconcileDate,expected);
 assert.throws(()=>C.defaults('2026-13'),/日期无法识别/);
});
test('上期余额固定零、退料保留负数；发货退料金额取小计',()=>{
 const g={amount:'10001',deliveryAmount:'12002',returnAmount:'-2001'},f=C.defaults('2026-11');let d=C.footer(g,f);assert.equal(d.total,'100.01');assert.equal(d.balance,'0.00');assert.equal(d.returns,'-20.01');assert.equal(f.receipts,undefined);assert.equal(f.afterSales,undefined);assert.equal(d.invoices[0].amount,'');
 Object.assign(f,{balance:'999',returns:'999'});d=C.footer(g,f);assert.equal(d.total,'100.01');assert.equal(d.delivery,'120.02');assert.equal(d.balance,'0.00');assert.equal(f.balance,'999');
 assert.throws(()=>C.footer(g,{...f,invoiced:'金额不明'}),/有效数值/);assert.throws(()=>C.footer(g,{...f,reconcileDate:''}),/选择对账日期/);
});
test('分组文件名采用双方明确简称和对账年月，未知公司保留全称',()=>{
 const groups=[
  {buyer:'浙江迈德斯特医疗器械科技有限公司',supplier:'河北瑞朗德医疗器械科技集团有限公司',month:'2026-06'},
  {buyer:'迈德斯特斯特医疗器械有限公司科技有限公司',supplier:'河北瑞朗德医疗器械科技有限公司',month:'2026-12'},
  {buyer:'迈德斯特(宁波)医疗科技有限公司',supplier:'杭州国源养老科技有限公司',month:'2026-06'},
  {buyer:'杭州国源养老科技有限公司',supplier:'迈德斯特（宁波）医疗器械科技有限公司',month:'2026-06'},
  {buyer:'其他采购公司',supplier:'其他供应公司',month:'2027-06'}
 ];const before=JSON.stringify(groups);
 assert.deepEqual(C.statementFileNames(groups),['迈德斯特&瑞朗德-2026年6月','迈德斯特&瑞朗德-2026年12月','迈德斯特（宁波）&国源-2026年6月','国源&迈德斯特（宁波）-2026年6月','其他采购公司&其他供应公司-2027年6月']);assert.equal(JSON.stringify(groups),before);
});
test('简称或文件名清理后重名仍独立输出，不覆盖不同分组',()=>{
 const group={buyer:'迈德斯特',supplier:'瑞朗德',month:'2026-06'};
 assert.deepEqual(C.statementFileNames([group,{...group,buyer:'浙江迈德斯特医疗器械科技有限公司'},group]),['迈德斯特&瑞朗德-2026年6月','迈德斯特&瑞朗德-2026年6月（2）','迈德斯特&瑞朗德-2026年6月（3）']);
 assert.deepEqual(C.statementFileNames([{...group,buyer:'测试/A'}, {...group,buyer:'测试:A'}]),['测试_A&瑞朗德-2026年6月','测试_A&瑞朗德-2026年6月（2）']);
});
test('同组织供应商月份的两文件合并一份，单据编号和上传类别隔离，退料零值保留退料',()=>{
 const files=[file('receipt',book([row(),row({单据编号:'CGRK002'}),row({单据编号:'CGRK003',计价数量:0,价税合计:0})])),file('return',book([row(),row({计价数量:1,价税合计:0}),row({单据编号:'CGTL003',计价数量:0,价税合计:0})]))];
 const before=JSON.stringify(files),result=C.parse(files),g=result.groups[0];
 assert.equal(result.groups.length,1);assert.equal(g.items.length,5);assert.equal(g.deliveryQuantity,'4');assert.equal(g.returnQuantity,'-3');assert.equal(g.deliveryAmount,'68');assert.equal(g.returnAmount,'-34');assert.equal(g.quantity,'1');assert.equal(g.amount,'34');
 const zero=g.items.find(i=>i.sourceNo==='CGTL003');assert.equal(zero.isReturn,true);assert.equal(zero.quantity,'0');assert.equal(zero.amount,'0');
 assert.equal(g.items.filter(i=>i.sourceNo==='CGRK001').length,2);assert.equal(JSON.stringify(files),before);
 const sources=g.items.flatMap(i=>i.sources);assert(sources.some(s=>s.kind==='receipt'&&s.fileName==='采购入库.xlsx'&&s.sheet==='Sheet1'&&s.row===2));assert(sources.some(s=>s.kind==='return'&&s.fileName==='采购退料.xlsx'&&s.sheet==='Sheet1'&&s.row===2));
});
test('槽位统一入库正数、退料负数；正负原值均接受，原始方向冲突仍阻止',()=>{
 for(const kind of ['receipt','return'])for(const negative of [false,true]){
  const g=parse(book([row({计价数量:negative?-2:2,价税合计:negative?-.34:.34})]),kind).groups[0],isReturn=kind==='return';
  assert.equal(g.quantity,isReturn?'-2':'2');assert.equal(g.amount,isReturn?'-34':'34');assert.equal(g.items[0].isReturn,isReturn);assert.equal(g.items[0].price,'0.1695');
  assert.equal(g[isReturn?'deliveryAmount':'returnAmount'],'0');assert.equal(g[isReturn?'deliveryQuantity':'returnQuantity'],'0');
 }
 for(const kind of ['receipt','return'])for(const r of [row({计价数量:-1}),row({价税合计:-1})])assert.throws(()=>parse(book([r]),kind),/正负方向不一致/);
});
test('源表总计按原符号核验再规范正负，两份文件分别校验且不净额混比',()=>{
 for(const kind of ['receipt','return']){
  const b=book([row({计价数量:-2,价税合计:-.34}),row({计价数量:3,价税合计:.51}),{供应商:'合计',计价数量:1,价税合计:.17}]);
  const g=parse(b,kind).groups[0];assert.equal(g.quantity,kind==='return'?'-5':'5');assert.equal(g.amount,kind==='return'?'-85':'85');
  b.Sheets.Sheet1.I4.v=.18;assert.throws(()=>parse(b,kind),/价税合计合计不一致/);
 }
 const receipts=book([row(),{供应商:'合计',计价数量:2,价税合计:.35}]),returns=book([row(),{供应商:'合计',计价数量:2,价税合计:.35}]);
 assert.throws(()=>C.parse([file('receipt',receipts),file('return',returns)]),/合计不一致/);
 const multiple=book([row(),{供应商:'小计',计价数量:2,价税合计:.34},{供应商:'合计',计价数量:2,价税合计:.34}]);assert.throws(()=>parse(multiple),/多个合计或小计/);
});
test('两个价税合计仅取税额后的明细金额，列位置变化不影响，原总计只校验一次',()=>{
 for(const kind of ['receipt','return'])for(const moveDetail of [false,true]){
  const base=headers.filter(h=>h!=='价税合计'),block=['税额','价税合计'];
  const hs=moveDetail?[...block,...base,'价税合计','入库单业务类型']:['入库单业务类型','价税合计',...base,...block];
  const amountCol=hs.indexOf('税额')+1,qtyCol=hs.indexOf('计价数量');
  const rows=[row({价税合计:.34}),row({价税合计:.51,计价数量:3})].map(r=>hs.map((h,c)=>h==='价税合计'?(c===amountCol?r[h]:.85):h==='税额'?.04:r[h]??''));
  const total=Array(hs.length).fill('');total[hs.indexOf('入库单业务类型')]='合计';total[amountCol]=.85;total[qtyCol]=5;
  const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([hs,...rows,total]),'明细');
  const result=parse(b,kind);assert.equal(result.amount,kind==='return'?'-85':'85');assert.equal(result.quantity,kind==='return'?'-5':'5');assert.equal(result.count,2);
  b.Sheets.明细[X.utils.encode_cell({r:0,c:hs.indexOf('税额')})].v='税额不明确';assert.throws(()=>parse(b,kind),/无法唯一识别明细/);
 }
});
test('无AP前缀过滤，单据号原文保留，输出首列为单据编号',()=>{
 const result=parse(book(['AP001','CGRK001','CGTL001','QT001'].map(单据编号=>row({单据编号}))));
 assert.equal(result.count,4);assert.equal(result.quantity,'8');assert.equal(result.amount,'136');assert.deepEqual(result.groups[0].items.map(i=>i.sourceNo),['AP001','CGRK001','CGTL001','QT001']);assert.equal(C.HEADERS[0],'单据编号');
});
test('供应商和物料名称别名、按槽位的日期和单据号别名均可识别',()=>{
 for(const [kind,dateLabel,numbers]of [['receipt','入库日期',['入库单号','采购入库号','采购入库单号']],['return','退料日期',['退料单号','采购退料号','采购退料单号']]])for(const numberLabel of numbers){
  const b=book([row()]);for(const [from,to]of [['供应商','供应商名称'],['物料名称','名称'],['业务日期',dateLabel],['单据编号',numberLabel]])renameHeader(b,from,to);
  const g=parse(b,kind).groups[0];assert.equal(g.supplier,'供应商甲');assert.equal(g.month,'2026-06');assert.equal(g.items[0].sourceNo,'CGRK001');assert.equal(g.items[0].name,'测试物料');
 }
});
test('业务日期和实际单据编号优先；不能用另一槽位日期或源单编号代替',()=>{
 for(const [kind,dateLabel,numberLabel]of [['receipt','入库日期','入库单号'],['return','退料日期','退料单号']]){
  const b=book([row({[dateLabel]:'2026/7/1',[numberLabel]:'错误备用单号',源单编号:'CGDD001'})],[...headers,dateLabel,numberLabel,'源单编号']);
  const g=parse(b,kind).groups[0];assert.equal(g.month,'2026-06');assert.equal(g.items[0].sourceNo,'CGRK001');
  const wrongDate=renameHeader(book([row()]),'业务日期',kind==='receipt'?'退料日期':'入库日期');assert.throws(()=>parse(wrongDate,kind),/表头|缺少/);
  assert.throws(()=>parse(renameHeader(book([row()]),'单据编号','源单编号'),kind),/表头|缺少/);
 }
});
test('计价数量优先，只有缺列时才按槽位使用实收数量或申请退料数量',()=>{
 const hs=[...headers,'实收数量','申请退料数量'],record=row({实收数量:12,申请退料数量:7});
 for(const [kind,expected,fallback]of [['receipt','2','12'],['return','-2','-7']]){
  assert.equal(parse(book([record],hs),kind).quantity,expected);
  assert.equal(parse(book([record],hs.filter(h=>h!=='计价数量')),kind).quantity,fallback);
  assert.throws(()=>parse(book([{...record,计价数量:''}],hs),kind),/计价数量.*为空/);
 }
 const duplicate=book([row()],[...headers,'计价数量']);assert.throws(()=>parse(duplicate),/重复/);
});
test('退料申请单按申请月份归组，原行金额与单价独立，单据编号列合计只用于校验',()=>{
 for(const gross of ['退料含税金额','退料含税价格']){
  const hs=['单据编号','申请组织','申请日期','供应商','物料编码','物料名称','申请退料数量',gross,'含税单价'];
  const detail=row({申请组织:'甲',申请日期:'2026/5/27',申请退料数量:3,[gross]:1.02,含税单价:0.3425});
  const total={单据编号:'合计',申请退料数量:3,[gross]:1.02};
  const result=parse(book([detail,total],hs),'return'),g=result.groups[0];
  assert.equal(result.count,1);assert.equal(g.buyer,'甲');assert.equal(g.month,'2026-05');
  assert.equal(g.returnQuantity,'-3');assert.equal(g.returnAmount,'-102');assert.equal(g.items[0].price,'0.3425');
  assert.throws(()=>parse(book([detail,{...total,[gross]:1.03}],hs),'return'),new RegExp(gross+'合计不一致'));
  assert.throws(()=>parse(book([{...detail,[gross]:''}],hs),'return'),new RegExp(gross+'）为空'));
  assert.throws(()=>parse(book([detail],[...hs,gross]),'return'),new RegExp('重复.*'+gross));
  assert.throws(()=>parse(book([detail],hs.filter(h=>h!=='含税单价')),'return'),/Sheet1 第 1 行.*缺少：含税单价$/);
 }
});
const returnColumns=['单据编号','退料日期','供应商','退料组织','单据状态','物料编码','物料名称','库存单位','批号','实退数量','仓库','仓位','仓位.配件仓仓位.编码','仓位.配件仓仓位.名称','开票结束状态','价税合计'];
const actualReturn={单据编号:'CGTL001',退料日期:'2026/11/26',退料组织:'采购组织甲',供应商:'供应商甲',物料编码:'00123',物料名称:'示例',实退数量:25,价税合计:1149.78};
test('无单价采购退料按退料组织和日期抵扣，保留原金额，推算单价不按显示值合并',()=>{
 const rows=[actualReturn,{...actualReturn,实退数量:30,价税合计:1379.73},{...actualReturn,实退数量:-25,价税合计:-1149.78}];
 const total={单据编号:'合计',实退数量:30,价税合计:1379.73};
 const b=book([...rows,total],returnColumns),before=JSON.stringify(b);
 const r=C.parse([file('receipt',book([row({业务日期:'2026/11/1',价税合计:4000})])),file('return',b)]);
 assert.equal(r.groups.length,1);assert.equal(r.count,4);assert.equal(r.amount,'32071');
 const g=r.groups[0];assert.equal(g.returnQuantity,'-80');assert.equal(g.returnAmount,'-367929');
 assert.deepEqual(g.items.filter(i=>i.isReturn).map(i=>[i.price,i.quantity,i.amount]),[['45.9912','-50','-229956'],['45.991','-30','-137973']]);
 assert.equal(JSON.stringify(b),before);
 assert.throws(()=>parse(book([...rows,{...total,实退数量:31}],returnColumns),'return'),/实退数量合计不一致/);
 assert.throws(()=>parse(book([...rows,{...total,价税合计:1379.72}],returnColumns),'return'),/价税合计合计不一致/);
 assert.throws(()=>parse(b,'receipt'),/缺少/);
});
test('实退数量为零时不推算，零金额单价为零，缺失和错误值仍拦截',()=>{
 const read=(overrides,cols=returnColumns)=>parse(book([{...actualReturn,...overrides}],cols),'return');
 const zero=read({实退数量:0,价税合计:0});assert.equal(zero.groups[0].items[0].price,null);assert.match(zero.warnings[0],/Sheet1!J2.*单价留空/);
 assert.equal(read({价税合计:0}).groups[0].items[0].price,'0');
 assert.equal(read({实退数量:3,价税合计:1}).groups[0].items[0].price,'0.33333333');
 assert.equal(read({实退数量:0.25,价税合计:1},[...returnColumns].reverse()).groups[0].items[0].price,'4');
 assert.throws(()=>read({实退数量:''}),/实退数量.*为空/);
 assert.throws(()=>read({价税合计:''}),/价税合计.*为空/);
 assert.throws(()=>read({实退数量:-1}),/正负方向不一致/);
 assert.throws(()=>read({},returnColumns.slice(0,-1)),/缺少.*价税合计/);
 const priced=[...returnColumns,'含税单价'];
 assert.equal(read({含税单价:45.99},priced).groups[0].items[0].price,'45.99');
 assert.throws(()=>read({含税单价:''},priced),/含税单价.*为空/);
});
test('每份文件独立要求有效表头，空数据表可用且不生成空对账单',()=>{
 const empty=book([]);for(const kind of ['receipt','return']){const r=parse(empty,kind);assert.deepEqual(r.groups,[]);assert.equal(r.count,0);assert.equal(r.quantity,'0');assert.equal(r.amount,'0');}
 const result=C.parse([file('receipt',empty),file('return',book([]))]);assert.deepEqual(result.groups,[]);assert.equal(result.count,0);
 const one=C.parse([file('receipt',empty),file('return',book([row()]))]);assert.equal(one.groups.length,1);assert.equal(one.amount,'-34');
 const invalid=X.utils.book_new();X.utils.book_append_sheet(invalid,X.utils.aoa_to_sheet([['无效表头']]),'Sheet1');assert.throws(()=>C.parse([file('receipt',book([row()])),file('return',invalid)]),/表头|缺少/);
});
test('空文件列表、非法类别、重复槽位都明确拒绝',()=>{
 assert.throws(()=>C.parse([]));assert.throws(()=>C.parse());assert.throws(()=>C.parse({}));
 assert.throws(()=>C.parse([file('other',book([row()]))]));assert.throws(()=>C.parse([file('',book([row()]))]));
 assert.throws(()=>C.parse([file('receipt',book([row()])),file('receipt',book([row({单据编号:'CGRK002'})]))]));
});
module.exports={book,row,headers};
