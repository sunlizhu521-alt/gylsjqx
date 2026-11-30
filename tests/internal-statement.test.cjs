const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../internal-statement-core.js');
const headers=['供应商','采购组织','源单编号','业务日期','物料编码','物料名称','计价数量','含税单价','价税合计','金额','备注'];
const row=(overrides={})=>Object.assign({供应商:'供应商甲',采购组织:'采购组织甲',源单编号:'AP001',业务日期:'2026/6/30',物料编码:'00123',物料名称:'测试物料',计价数量:2,含税单价:0.1695,价税合计:0.34,金额:0.3,备注:'原备注'},overrides);
function book(rows){const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers,...rows.map(r=>headers.map(h=>r[h]??''))]),'Sheet1');return b;}
test('按采购组织供应商月份隔离，同编码同单价精确合计，备注去重且保留源顺序与前导零',()=>{
 const b=book([row(),row({计价数量:3,价税合计:0.51,备注:'另一备注'}),row({计价数量:1,价税合计:0.17}),row({含税单价:0.2,价税合计:0.4}),row({采购组织:'采购组织乙'}),row({供应商:'供应商乙'}),row({业务日期:'2026/7/1'})]);
 const before=JSON.stringify(b),r=C.parse(b,'源.xlsx');assert.equal(r.count,7);assert.equal(r.groups.length,4);assert.equal(r.groups[0].items.length,2);const i=r.groups[0].items[0];assert.equal(i.code,'00123');assert.equal(i.quantity,'6');assert.equal(i.price,'0.1695');assert.equal(i.amount,'102');assert.equal(i.note,'原备注\n另一备注');assert.deepEqual(i.sources.map(s=>s.row),[2,3,4]);assert.equal(JSON.stringify(b),before);
});
test('金额取价税合计，不用显示单价重新乘算；零和退货负数保留',()=>{
 const r=C.parse(book([row({计价数量:8,价税合计:1.36}),row({计价数量:-1,价税合计:-0.17}),row({计价数量:0,价税合计:0})]),'源.xlsx');assert.equal(r.quantity,'7');assert.equal(r.amount,'119');assert.equal(r.count,3);
 assert.equal(C.amountText(C.decimal('(1,234.56)','金额',2)),'-1234.56');assert.equal(C.decimalText(C.decimal('1.00000001')),'1.00000001');
});
test('显示为同一两位单价的原始价格仍分别成行',()=>{
 const r=C.parse(book([row({含税单价:0.1695}),row({含税单价:0.17})]),'源.xlsx');
 assert.equal(r.groups[0].items.length,2);assert.deepEqual(r.groups[0].items.map(i=>i.price),['0.1695','0.17']);assert.equal(r.amount,'68');
});
test('按表头读取不同位置，日期带时间和1904纪元正确，合计行不重复计入',()=>{
 const b=book([row({业务日期:'2026/6/30 12:30:00'}),{供应商:'合计',计价数量:2,价税合计:0.34}]);const a=X.utils.sheet_to_json(b.Sheets.Sheet1,{header:1}).map(r=>r.reverse());b.Sheets.Sheet1=X.utils.aoa_to_sheet(a);assert.equal(C.parse(b,'源.xlsx').groups[0].month,'2026-06');
 const n=book([row({业务日期:44860})]);n.Workbook={WBProps:{date1904:true}};assert.equal(C.parse(n,'源.xlsx').groups[0].month,'2026-10');
});
test('空值、异常、无缓存公式和合计差异明确阻止，不静默丢行或转零',()=>{
 for(const h of ['供应商','采购组织','计价数量','价税合计','物料编码'])assert.throws(()=>C.parse(book([row({[h]:''})]),'源.xlsx'),/为空或异常/);
 for(const v of ['待定','12abc','1.234'])assert.throws(()=>C.parse(book([row({价税合计:v})]),'源.xlsx'),/有效数值|小数/);
 assert.throws(()=>C.parse(book([row({业务日期:'2026/2/30'})]),'源.xlsx'),/日期无法识别/);
 assert.throws(()=>C.parse(book([row(),{供应商:'合计',计价数量:3,价税合计:0.34}]),'源.xlsx'),/计价数量合计不一致/);
 const b=book([row()]);b.Sheets.Sheet1.I2={t:'n',f:'A100'};assert.throws(()=>C.parse(b,'源.xlsx'),/为空或异常|公式/);
});
test('同编码不同名称完整保留并提示，标识不安全数字不猜测',()=>{
 const r=C.parse(book([row(),row({物料名称:'另一个名称'})]),'源.xlsx');assert.equal(r.groups[0].items[0].name,'测试物料\n另一个名称');assert.equal(r.warnings.length,1);
 assert.throws(()=>C.parse(book([row({物料编码:123.4})]),'源.xlsx'),/完整整数/);
});
test('各对账月份默认次月10日，支持跨年及闰年，不依赖今天',()=>{
 for(const [month,expected]of [['2026-06','2026-07-10'],['2026-11','2026-12-10'],['2026-12','2027-01-10'],['2024-02','2024-03-10'],['2026-02','2026-03-10']])assert.equal(C.defaults(month).reconcileDate,expected);
 assert.throws(()=>C.defaults('2026-13'),/日期无法识别/);
});
test('上期余额固定零、退货保留负数；发货退货金额取小计',()=>{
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
test('不同源单编号、正负方向不合并；零金额按数量方向，均为零保留送货',()=>{
 const result=C.parse(book([row(),row({源单编号:'AP002'}),row({计价数量:-2,价税合计:-.34}),row({计价数量:-1,价税合计:0}),row({源单编号:'AP003',计价数量:0,价税合计:0})]),'源.xlsx'),g=result.groups[0];
 assert.equal(g.items.length,4);assert.equal(g.deliveryQuantity,'4');assert.equal(g.returnQuantity,'-3');assert.equal(g.deliveryAmount,'68');assert.equal(g.returnAmount,'-34');assert.equal(g.quantity,'1');assert.equal(g.amount,'34');assert.equal(g.items.at(-1).isReturn,false);assert.equal(g.items.at(-1).amount,'0');
 for(const r of [row({计价数量:-1}),row({价税合计:-1})])assert.throws(()=>C.parse(book([r]),'源.xlsx'),/正负方向不一致/);
 assert.throws(()=>C.parse(book([row({源单编号:''})]),'源.xlsx'),/源单编号.*为空/);
});
test('两个价税合计仅取税额后的明细金额，列位置变化不影响，原总计只校验一次',()=>{
 for(const moveDetail of [false,true]){
  const base=headers.filter(h=>h!=='价税合计'),block=['税额','价税合计'];
  const hs=moveDetail?[...block,...base,'价税合计','入库单业务类型']:['入库单业务类型','价税合计',...base,...block];
  const amountCol=hs.indexOf('税额')+1,qtyCol=hs.indexOf('计价数量');
  const rows=[row({价税合计:.34}),row({价税合计:.51,计价数量:3})].map(r=>hs.map((h,c)=>h==='价税合计'?(c===amountCol?r[h]:.85):h==='税额'?.04:r[h]??''));
  const total=Array(hs.length).fill('');total[hs.indexOf('入库单业务类型')]='合计';total[amountCol]=.85;total[qtyCol]=5;
  const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([hs,...rows,total]),'应付单');
  const result=C.parse(b,'源.xlsx');assert.equal(result.amount,'85');assert.equal(result.quantity,'5');assert.equal(result.count,2);
  b.Sheets.应付单[X.utils.encode_cell({r:0,c:hs.indexOf('税额')})].v='税额不明确';assert.throws(()=>C.parse(b,'源.xlsx'),/无法唯一识别明细/);
 }
});
test('只有退货或只有送货时，另一分类合计仍为明确零',()=>{
 for(const negative of [false,true]){const g=C.parse(book([row({计价数量:negative?-2:2,价税合计:negative?-.34:.34})]),'源.xlsx').groups[0];assert.equal(g[negative?'deliveryAmount':'returnAmount'],'0');assert.equal(g[negative?'deliveryQuantity':'returnQuantity'],'0');}
});
module.exports={book,row,headers};

test('只保留AP应付单，CGRK及其他来源不进入分组或合计，源表总计仍按完整明细核验',()=>{
 const b=book([
  row({源单编号:'AP00025117',计价数量:60,含税单价:706.25,价税合计:42375}),
  row({源单编号:'CGRK41921',计价数量:35,含税单价:706.25,价税合计:24718.75}),
  row({源单编号:'CGRK41357',采购组织:'仅入库组织',供应商:'仅入库供应商',计价数量:40,含税单价:706.25,价税合计:28250}),
  row({源单编号:'QT001',业务日期:'2026/7/1',计价数量:1,含税单价:1,价税合计:1}),
  {供应商:'合计',计价数量:136,价税合计:95344.75}
 ]),before=JSON.stringify(b),result=C.parse(b,'混合.xlsx');
 assert.equal(result.count,1);assert.equal(result.groups.length,1);assert.equal(result.quantity,'60');assert.equal(result.amount,'4237500');
 const g=result.groups[0];assert.equal(g.deliveryQuantity,'60');assert.equal(g.deliveryAmount,'4237500');assert.equal(g.returnAmount,'0');
 assert.deepEqual(g.items.map(i=>i.sourceNo),['AP00025117']);assert.equal(C.footer(g,C.defaults(g.month)).total,'42375.00');
 assert(result.warnings.some(w=>/2 条 CGRK/.test(w)));assert(result.warnings.some(w=>/1 条其他非 AP/.test(w)));
 assert.equal(C.HEADERS[0],'应付单号');assert.equal(JSON.stringify(b),before);
 b.Sheets.Sheet1.I6.v=95344.74;assert.throws(()=>C.parse(b,'错误总计.xlsx'),/价税合计合计不一致/);
});
test('AP零金额及负数退货保留，前后空格大小写兼容，排除采购入库正负数',()=>{
 const result=C.parse(book([
  row({源单编号:' ap0001 ',计价数量:0,价税合计:0}),
  row({源单编号:'AP0002',计价数量:-2,价税合计:-.34}),
  row({源单编号:' cgrk001 ',计价数量:2,价税合计:.34}),
  row({源单编号:'CGRK002',计价数量:-2,价税合计:-.34})
 ]),'零和负数.xlsx');
 assert.equal(result.count,2);assert.equal(result.quantity,'-2');assert.equal(result.amount,'-34');assert.equal(result.groups[0].deliveryAmount,'0');assert.equal(result.groups[0].returnAmount,'-34');
 assert.deepEqual(result.groups[0].items.map(i=>i.sourceNo),['ap0001','AP0002']);
});
test('仅含采购入库或其他来源时明确提示没有AP应付明细，不生成空对账单',()=>{
 for(const sourceNo of ['CGRK001','QT001'])assert.throws(()=>C.parse(book([row({源单编号:sourceNo})]),'无应付.xlsx'),/没有 AP 开头/);
});
