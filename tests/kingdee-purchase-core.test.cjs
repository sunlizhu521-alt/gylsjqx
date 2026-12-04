const test = require('node:test'), assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const C = require('../kingdee-purchase-core.js');

const headers = {
  orders: ['单据编号','采购日期','供应商','单据状态','采购组织','关闭状态','物料名称','业务关闭','采购单位','累计入库数量','剩余入库数量','采购数量','委外领料套数','物料编码','交货日期','是否赠品','创建人','事业部','运营','创建日期'],
  receipts: ['单据类型','单据编号','入库日期','供应商','单据状态','物料编码','物料名称','实收数量','批号','仓库','含税单价','税率(%)','单价','金额','价税合计','订单单号','SKU'],
  division: ['正确物料编码','SKU'],
  warehouses: ['金蝶名称','仓库类型']
};
const defaults = {
  orders: {'单据编号':'CGDD0001','采购日期':'2026/11/1','供应商':'测试供应商','单据状态':'已审核','采购组织':'测试采购组织','关闭状态':'未关闭','物料名称':'测试商品','业务关闭':'正常','采购单位':'个','累计入库数量':40,'剩余入库数量':60,'采购数量':100,'物料编码':'00123','交货日期':'2026/11/15 00:00:00','是否赠品':'否','创建人':'采购员','创建日期':'2026-10-31','事业部':'海外事业一部','运营':'运营甲'},
  receipts: {'单据类型':'标准采购入库','单据编号':'CGRK0001','入库日期':'2026/11/10','供应商':'测试供应商','单据状态':'已审核','物料编码':'00123','物料名称':'测试商品','实收数量':40,'仓库':'测试入库仓','订单单号':'CGDD0001','SKU':'SKU-01'},
  division: {'正确物料编码':'00123','SKU':'SKU-01'},
  warehouses: {'金蝶名称':'测试入库仓','仓库类型':'采购&交易入库仓'}
};
const sheetName = kind => kind === 'division' ? '产品线明细' : kind === 'warehouses' ? '仓库汇总' : 'Sheet1';
function book(kind, records = [{}], customHeaders = headers[kind], name = sheetName(kind)) {
  const b = X.utils.book_new();
  X.utils.book_append_sheet(b, X.utils.aoa_to_sheet([customHeaders, ...records.map(record => customHeaders.map(key => ({...defaults[kind], ...record})[key] ?? ''))]), name);
  return b;
}
function source(kind, records = [{}]) { return C.readSource(book(kind, records), kind, kind + '.xlsx'); }
function run(records = {}, options = {}) {
  const inputs = Object.fromEntries(Object.keys(headers).map(kind => [kind, source(kind, records[kind] ?? [{}])]));
  return C.build(inputs, {month:'2026-11', orderStatus:'', receiptStatus:'', warehouseTypes:null, ...options});
}
function exportedRows(sheet, kind) {
  return X.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true}).slice(1).map((row,r)=>row.map((value,c)=>{
    const cell=sheet[X.utils.encode_cell({r:r+1,c})];
    return cell?.t==='n' && ['采购日期','入库日期'].includes(C.HEADERS[kind][c])?X.SSF.format('yyyy-mm-dd',cell.v):value;
  }));
}
function issues(result) { return [...(result.errors || []), ...(result.warnings || [])].join('\n'); }
function valueCell(b, kind, key, row, cell) { b.Sheets[sheetName(kind)][X.utils.encode_cell({r:row - 1,c:headers[kind].indexOf(key)})] = cell; }

test('数量显示格式不改变精度，不可精确表示的原值和汇总须阻止导出', () => {
  const b = book('orders');
  valueCell(b,'orders','采购数量',2,{t:'n',v:1.2345,z:'0'});
  const inputs = Object.fromEntries(Object.keys(headers).map(kind=>[kind,kind==='orders'?C.readSource(b,kind,'整数显示.xlsx'):source(kind)]));
  assert.equal(C.build(inputs,{month:'2026-11'}).stats.purchaseQty,1.2345);
  for (const amount of ['9007199254740993','0.1234567890123456789','1e-999']) {
    const parsed = source('orders',[{'采购数量':amount}]);
    assert.match(parsed.errors.join(' '),/可精确表示/);
  }
  const overflow = run({orders:[{'采购数量':Number.MAX_SAFE_INTEGER},{'采购数量':2}]});
  assert.match(overflow.errors.join(' '),/汇总数量超出可精确表示/);
  assert.equal(overflow.stats.purchaseQty,null);
});

test('固定三个工作表表头、文件名及北京时间上月边界', () => {
  assert.deepEqual(C.HEADERS.orders, ['创建人','事业部','运营','采购组织','供应商','采购订单号','采购日期','物料编码','SKU','名称','采购数量','交付数量','未交付数量']);
  assert.deepEqual(C.HEADERS.receipts, ['创建人','事业部','运营','采购组织','供应商','采购订单号','采购入库号','入库日期','物料编码','SKU','名称','仓库类型','仓库名称','采购入库数量','内部交易入库数量']);
  assert.deepEqual(C.HEADERS.deliveries, ['创建人','事业部','运营','采购组织','供应商','采购订单号','入库单号','物料编码','SKU','名称','仓库类型','仓库名称','入库分类','采购日期','入库日期','约定交货日期','入库数量','逾期天数','交付判断','核对说明']);
  assert.equal(C.filename('2026-11'), '2026年11月金蝶采购订单和采购入库单.xlsx');
  assert.equal(C.previousMonth(new Date('2026-12-31T15:59:59Z')), '2026-11');
  assert.equal(C.previousMonth(new Date('2026-12-31T16:00:00Z')), '2026-12');
  assert.equal(C.previousMonth(new Date('2026-02-28T16:00:00Z')), '2026-02');
  for (const month of ['', '2026-13', '2026-1']) assert.throws(() => C.filename(month));
});

test('四种关闭组合分别归一，累计及剩余真正空白按0，重复明细不去重', () => {
  const records = [
    {'物料编码':'a','关闭状态':'未关闭','业务关闭':'业务关闭'},
    {'物料编码':'b','关闭状态':'未关闭','业务关闭':'正常'},
    {'物料编码':'c','关闭状态':'已关闭','业务关闭':'正常'},
    {'物料编码':'d','关闭状态':'已关闭','业务关闭':'业务关闭'},
    {'物料编码':'e','关闭状态':'已关闭','业务关闭':'正常','累计入库数量':'','剩余入库数量':''},
    {'物料编码':'f','累计入库数量':'','剩余入库数量':''},
    {'物料编码':'b','关闭状态':'未关闭','业务关闭':'正常'}
  ];
  const result = run({orders:records,receipts:[]});
  assert.equal(result.stats.orderCount, 7);
  const quantities = Object.fromEntries(result.orders.rows.map(row => [row[7],row.slice(10)]));
  assert.deepEqual(quantities, {a:[100,40,60],b:[200,80,120],c:[40,40,0],d:[100,40,0],e:[0,0,0],f:[100,0,0]});
  assert.equal(result.stats.purchaseQty, 540);
  assert.equal(result.stats.deliveredQty, 200);
  assert.equal(result.stats.remainingQty, 180);
  assert.deepEqual(result.errors, []);
});

test('按采购与入库各自业务月份筛选，订单查找仍包含往月且不因状态过滤丢失关联', () => {
  const result = run({
    orders:[{'采购日期':'2026/10/31','单据状态':'创建'},{'单据编号':'CGDD0002','采购日期':'2026/11/30 23:59:59'},{'单据编号':'CGDD0003','采购日期':'2026/12/1'}],
    receipts:[{}, {'单据编号':'CGRK0002','入库日期':'2026/10/31'}, {'单据编号':'CGRK0003','入库日期':'2026/12/1'}]
  },{orderStatus:'已审核'});
  assert.equal(result.stats.orderCount, 1);
  assert.equal(result.stats.receiptCount, 1);
  assert.equal(result.deliveries.rows[0][1], '海外事业一部');
  assert.equal(result.deliveries.rows[0][2], '运营甲');
  assert.equal(result.deliveries.rows[0][18], '按期');
});

test('采购入库三类与其他单据分类，全部状态默认纳入，仓库筛选只影响入库', () => {
  const kinds = ['标准采购入库','委外入库单','工厂端内部交易采购入库单','跨境交易采购入库单','销售公司内部交易采购入库单'];
  const inputs = {receipts:kinds.map((type,i) => ({'单据类型':type,'单据编号':'CGRK'+i,'实收数量':i+1,'仓库':i===4?'材料仓':'测试入库仓','单据状态':i===3?'审核中':'已审核'})), warehouses:[{}, {'金蝶名称':'材料仓','仓库类型':'生产材料仓'}]};
  const all = run(inputs);
  assert.equal(all.stats.receiptCount, 5);
  assert.equal(all.stats.purchaseReceiptQty, 6);
  assert.equal(all.stats.internalReceiptQty, 9);
  assert.equal(all.stats.receiptQty, 15);
  assert(all.filters.receiptStatuses.includes('审核中'));
  const selected = run(inputs,{receiptStatus:'已审核',warehouseTypes:['采购&交易入库仓']});
  assert.equal(selected.stats.receiptCount,3);
  assert.equal(selected.stats.receiptQty,6);
  assert.equal(selected.stats.purchaseQty,100);
  assert.equal(selected.stats.orderCount,1);
});

test('供应商分类精确识别四家内部供应商，三表分组隔离且不改变入库单据类型分类', () => {
  const names=['MATESIDE GLOBAL US INC.','杭州奇邦医疗器械有限公司','浙江迈德斯特医疗器械科技有限公司','杭州欧德佳医疗器械有限公司',' mateside  global us inc. ','杭州奇邦医疗器械有限公司分公司','杭州欧德佳医疗器械科技有限公司','MATESIDE GLOBAL US INC',''];
  const input={
    orders:names.map((name,i)=>({'供应商':name,'单据编号':'CG'+i,'采购数量':i+1})),
    receipts:names.map((name,i)=>({'供应商':name,'单据编号':'RK'+i,'订单单号':'CG'+i,'实收数量':i+1,'单据类型':i%2?'销售公司内部交易采购入库单':'标准采购入库'}))
  };
  const before=JSON.stringify(input),all=run(input);
  assert.deepEqual(all.filters.supplierGroups,['内部交易供应商','非内部交易供应商','（空白）']);
  const groups=[['内部交易供应商',[0,1,2,3,4],15],['非内部交易供应商',[5,6,7],21],['（空白）',[8],9]];
  let totalOrders=0,totalReceipts=0;
  for(const [group,indices,quantity] of groups){
    const result=run(input,{supplierGroups:[group]});
    assert.deepEqual(result.orders.rows.map(row=>row[5]),indices.map(i=>'CG'+i));
    assert.deepEqual(result.receipts.rows.map(row=>row[6]),indices.map(i=>'RK'+i));
    assert.deepEqual(result.deliveries.rows.map(row=>row[6]),indices.map(i=>'RK'+i));
    assert.equal(result.stats.purchaseQty,quantity);assert.equal(result.stats.receiptQty,quantity);
    assert.deepEqual(result.deliveries.rows.map(row=>row[12]),indices.map(i=>i%2?'内部交易入库':'采购入库'));
    totalOrders+=result.stats.orderCount;totalReceipts+=result.stats.receiptCount;
  }
  assert.equal(totalOrders,all.stats.orderCount);assert.equal(totalReceipts,all.stats.receiptCount);
  const internal=run(input,{supplierGroups:['内部交易供应商']});
  assert.equal(internal.stats.purchaseReceiptQty,9);assert.equal(internal.stats.internalReceiptQty,6);
  assert.equal(internal.orders.rows[4][4],'mateside  global us inc.');
  const combined=run(input,{supplierGroups:['内部交易供应商','非内部交易供应商','内部交易供应商']});
  assert.equal(combined.stats.orderCount,8);assert.equal(combined.stats.receiptCount,8);
  assert.equal(combined.stats.purchaseQty,36);assert.equal(combined.stats.receiptQty,36);
  for(const value of [null,undefined])assert.deepEqual(run(input,{supplierGroups:value}),all);
  assert.deepEqual(run(input,{supplierGroups:all.filters.supplierGroups}),all);
  const empty=run(input,{supplierGroups:[]});
  for(const kind of ['orders','receipts','deliveries'])assert.deepEqual(empty[kind].rows,[]);
  assert.equal(empty.stats.purchaseQty,0);assert.equal(empty.stats.receiptQty,0);
  assert.deepEqual(run().filters.supplierGroups,['内部交易供应商','非内部交易供应商']);
  assert.equal(JSON.stringify(input),before);
  for(const value of ['内部交易供应商',0,{},[null],[1]])assert.throws(()=>run(input,{supplierGroups:value}),/供应商分类筛选/);
});

test('供应商分类与月份状态履约分类人员仓库相交，入库按自身来源供应商独立分类', () => {
  const supplier='杭州奇邦医疗器械有限公司';
  const input={
    orders:[
      {'单据编号':'CG1','供应商':supplier,'创建人':'李奇'},
      {'单据编号':'CG2','供应商':'其他供应商','创建人':'李奇'},
      {'单据编号':'CG3','供应商':supplier,'创建人':'其他人员'},
      {'单据编号':'CG4','供应商':supplier,'创建人':'李奇','采购日期':'2026/10/31','单据状态':'创建'}
    ],
    receipts:[
      {'单据编号':'RK1','订单单号':'CG1','供应商':supplier},
      {'单据编号':'RK2','订单单号':'CG2','供应商':'其他供应商'},
      {'单据编号':'RK3','订单单号':'CG3','供应商':supplier},
      {'单据编号':'RK4','订单单号':'CG4','供应商':supplier,'仓库':'材料仓','单据状态':'审核中'}
    ],
    warehouses:[{}, {'金蝶名称':'材料仓','仓库类型':'生产材料仓'}]
  };
  const result=run(input,{supplierGroups:['内部交易供应商'],orderCreatorGroups:['采购履约'],orderCreators:['李奇'],orderStatuses:['已审核'],receiptStatuses:['已审核'],warehouseTypes:['采购&交易入库仓']});
  assert.deepEqual(result.orders.rows.map(row=>row[5]),['CG1']);
  assert.deepEqual(result.receipts.rows.map(row=>row[6]),['RK1']);
  assert.deepEqual(result.deliveries.rows.map(row=>row[6]),['RK1']);
  assert.equal(result.stats.purchaseQty,100);assert.equal(result.stats.receiptQty,40);
  const independent=run({orders:[{'供应商':'其他供应商'}],receipts:[{'供应商':supplier}]},{supplierGroups:['内部交易供应商']});
  assert.equal(independent.stats.orderCount,0);assert.equal(independent.stats.receiptCount,1);
  assert.equal(independent.deliveries.rows[0][4],supplier);
  assert.match(independent.deliveries.rows[0][19],/未找到采购订单号/);
  assert.deepEqual(run({orders:[{'供应商':''}],receipts:[]}).filters.supplierGroups,['内部交易供应商','非内部交易供应商','（空白）']);
  assert.deepEqual(run({orders:[],receipts:[{'供应商':''}]}).filters.supplierGroups,['内部交易供应商','非内部交易供应商','（空白）']);
});

test('内部供应商名单可新增移除或清空，标准化去重且各次整理配置互不污染', () => {
  const defaults=['MATESIDE GLOBAL US INC.','杭州奇邦医疗器械有限公司','浙江迈德斯特医疗器械科技有限公司','杭州欧德佳医疗器械有限公司'];
  assert.deepEqual(C.DEFAULT_INTERNAL_SUPPLIERS,defaults);assert(Object.isFrozen(C.DEFAULT_INTERNAL_SUPPLIERS));
  const names=['杭州奇邦医疗器械有限公司','新增供应商','MATESIDE GLOBAL US INC.',''];
  const input={
    orders:names.map((name,i)=>({'供应商':name,'单据编号':'CG'+i,'采购数量':i+1})),
    receipts:names.map((name,i)=>({'供应商':name,'单据编号':'RK'+i,'订单单号':'CG'+i,'实收数量':i+1}))
  };
  const selected={supplierGroups:['内部交易供应商']},baseline=run(input,selected);
  assert.deepEqual(baseline.orders.rows.map(row=>row[5]),['CG0','CG2']);
  const added=run(input,{...selected,internalSuppliers:[...defaults,' 新增供应商 ','新增供应商']});
  assert.equal(added.stats.orderCount,3);assert.equal(added.stats.purchaseQty,6);
  assert.equal(added.stats.receiptCount,3);assert.equal(added.stats.receiptQty,6);
  assert.deepEqual(added.deliveries.rows.map(row=>row[6]),['RK0','RK1','RK2']);
  const override=[' ｍａｔｅｓｉｄｅ  global us inc. ','MATESIDEGLOBALUSINC.'];
  const copy=[...override],removed=run(input,{...selected,internalSuppliers:override});
  assert.deepEqual(override,copy);
  assert.deepEqual(removed.orders.rows.map(row=>row[5]),['CG2']);
  assert.deepEqual(removed.receipts.rows.map(row=>row[6]),['RK2']);
  assert.deepEqual(removed.deliveries.rows.map(row=>row[6]),['RK2']);
  assert.equal(removed.stats.purchaseQty,3);assert.equal(removed.stats.receiptQty,3);
  const cleared=run(input,{...selected,internalSuppliers:[]});
  for(const kind of ['orders','receipts','deliveries'])assert.deepEqual(cleared[kind].rows,[]);
  const other=run(input,{supplierGroups:['非内部交易供应商'],internalSuppliers:[]});
  assert.equal(other.stats.orderCount,3);assert.equal(other.stats.receiptCount,3);
  assert.equal(other.stats.purchaseQty,6);assert.equal(other.stats.receiptQty,6);
  const blank=run(input,{supplierGroups:['（空白）'],internalSuppliers:[]});
  assert.equal(blank.stats.orderCount,1);assert.equal(blank.stats.receiptCount,1);
  assert.deepEqual(run(input,selected),baseline);
  assert.deepEqual(run(input,{...selected,internalSuppliers:undefined}),baseline);
  assert.deepEqual(run(input,{internalSuppliers:[]}),run(input));
  assert.deepEqual(C.DEFAULT_INTERNAL_SUPPLIERS,defaults);
});

test('内部供应商名单拒绝异常类型和空白名称，不静默套用默认名单', () => {
  for(const internalSuppliers of [null,0,'杭州奇邦医疗器械有限公司',{},[null],[1],[''],[' \n　 ']]){
    assert.throws(()=>run({}, {internalSuppliers}),/内部交易供应商名单/);
  }
});

test('采购及入库状态支持多选和空选，重复选项不重复统计，空白状态可单独选择', () => {
  const input = {
    orders:[{}, {'单据编号':'CGDD2','单据状态':'创建'}, {'单据编号':'CGDD3','单据状态':''}],
    receipts:[{}, {'单据编号':'RK2','单据状态':'审核中'}, {'单据编号':'RK3','单据状态':''}]
  };
  const all=run(input);
  assert.equal(all.stats.orderCount,3);
  assert.equal(all.stats.receiptCount,3);
  const selected=run(input,{orderStatuses:['已审核','创建','已审核'],receiptStatuses:['已审核','审核中','审核中']});
  assert.equal(selected.stats.orderCount,2);
  assert.equal(selected.stats.purchaseQty,200);
  assert.equal(selected.stats.receiptCount,2);
  assert.equal(selected.stats.receiptQty,80);
  assert.equal(selected.deliveries.rows.length,2);
  const blank=run(input,{orderStatuses:['（空白）'],receiptStatuses:['（空白）']});
  assert.deepEqual(blank.orders.rows.map(row=>row[5]),['CGDD3']);
  assert.deepEqual(blank.receipts.rows.map(row=>row[6]),['RK3']);
  const noOrders=run(input,{orderStatuses:[]});
  assert.deepEqual(noOrders.orders.rows,[]);
  assert.deepEqual(noOrders.receipts,all.receipts);
  assert.deepEqual(noOrders.deliveries,all.deliveries);
  const noReceipts=run(input,{receiptStatuses:[]});
  assert.deepEqual(noReceipts.receipts.rows,[]);
  assert.deepEqual(noReceipts.deliveries.rows,[]);
  assert.deepEqual(noReceipts.orders,all.orders);
});

test('状态多选与月份仓库叠加，入库关联仍使用全部上传订单', () => {
  const input={
    orders:[{'采购日期':'2026/10/31','单据状态':'创建'},{'单据编号':'CGDD2'}],
    receipts:[
      {},
      {'单据编号':'RK2','单据状态':'审核中','仓库':'材料仓','实收数量':12},
      {'单据编号':'RK3','单据状态':'创建','仓库':'材料仓','实收数量':5},
      {'单据编号':'RK4','单据状态':'审核中','实收数量':8,'入库日期':'2026/10/31'},
      {'单据编号':'RK5','单据状态':'审核中','仓库':'样品仓','实收数量':7}
    ],
    warehouses:[{}, {'金蝶名称':'材料仓','仓库类型':'生产材料仓'}, {'金蝶名称':'样品仓','仓库类型':'样品仓'}]
  };
  const result=run(input,{orderStatuses:['已审核'],receiptStatuses:['已审核','审核中'],warehouseTypes:['采购&交易入库仓','生产材料仓']});
  assert.equal(result.stats.orderCount,1);
  assert.equal(result.stats.receiptCount,2);
  assert.equal(result.stats.receiptQty,52);
  assert.deepEqual(result.deliveries.rows.map(row=>row[6]),['CGRK0001','RK2']);
  assert(result.deliveries.rows.every(row=>row[1]==='海外事业一部' && row[2]==='运营甲' && row[18]==='按期'));
});

test('新状态筛选的全部值覆盖旧单选，旧字段缺省兼容，非法类型明确报错', () => {
  const input={orders:[{}, {'单据状态':'创建','单据编号':'CGDD2'}],receipts:[{}, {'单据状态':'审核中','单据编号':'RK2'}]};
  const all=run(input);
  assert.deepEqual(run(input,{orderStatus:'创建',receiptStatus:'审核中'}).stats,run(input,{orderStatuses:['创建'],receiptStatuses:['审核中']}).stats);
  for(const value of [null,undefined]) {
    assert.deepEqual(run(input,{orderStatus:'创建',receiptStatus:'审核中',orderStatuses:value,receiptStatuses:value}),all);
  }
  for(const [key,label] of [['orderStatuses','采购单据状态'],['receiptStatuses','入库单据状态']]) {
    for(const value of ['已审核',0,{},[null],[1]]) assert.throws(()=>run(input,{[key]:value}),new RegExp(label+'筛选'));
  }
});

test('创建人按表头定位且缺列兼容，源值及空白不从运营或其他人名推断', () => {
  const moved=book('orders',[{'创建人':'李奇'},{'单据编号':'CGDD2','创建人':''}], [...headers.orders].reverse());
  const parsed=C.readSource(moved,'orders','创建人移位.xlsx');
  assert.deepEqual(parsed.errors,[]);
  assert.deepEqual(parsed.rows.map(row=>row.creator),['李奇','']);
  assert.deepEqual(parsed.warnings,[]);
  const absent=C.readSource(book('orders',[{},{}],headers.orders.filter(h=>h!=='创建人')),'orders','旧采购订单.xlsx');
  assert.deepEqual(absent.errors,[]);
  assert.deepEqual(absent.rows.map(row=>row.creator),['','']);
  assert.equal(absent.warnings.length,1);
  assert.match(absent.warnings[0],/旧采购订单.xlsx \/ Sheet1 第 1 行.*缺少“创建人”列.*（空白）/);
  const inputs={orders:absent,receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  const result=C.build(inputs,{month:'2026-11',orderCreators:['（空白）']});
  assert.equal(result.stats.orderCount,2);
  assert.deepEqual(result.filters.orderCreators,['（空白）']);
  const invalid=book('orders');
  for(const cell of [{t:'e',v:23},{t:'s',f:'A99'},{t:'s',f:'A99',v:''}]){
    valueCell(invalid,'orders','创建人',2,cell);
    assert.match(C.readSource(invalid,'orders','错误人名.xlsx').errors.join(' '),/错误人名.xlsx \/ Sheet1 第 2 行 Q2（创建人）.*公式/);
  }
  valueCell(invalid,'orders','创建人',2,{t:'s',f:'A99',v:'李奇'});
  const valid=C.readSource(invalid,'orders','有效人名.xlsx');
  assert.deepEqual(valid.errors,[]);assert.equal(valid.rows[0].creator,'李奇');
});

test('创建人多选只筛采购汇总，与月份及状态相交且不改变入库或交付关联', () => {
  const input={orders:[
    {'创建人':'李奇'},
    {'创建人':'徐英','单据编号':'CGDD2','采购数量':10,'累计入库数量':0,'剩余入库数量':10},
    {'创建人':'李奇','单据编号':'CGDD3','采购数量':20,'单据状态':'创建'},
    {'创建人':'徐英','单据编号':'CGDD4','采购数量':30,'采购日期':'2026/10/31'},
    {'创建人':'','单据编号':'CGDD5','采购数量':5},
    {'创建人':'李 奇','单据编号':'CGDD6','采购数量':7}
  ]};
  const all=run(input);
  assert.deepEqual(all.filters.orderCreators,['李奇','徐英','（空白）','李 奇']);
  for(const value of [null,undefined])assert.deepEqual(run(input,{orderCreators:value}),all);
  const selected=run(input,{orderCreators:['李奇','徐英','李奇'],orderStatuses:['已审核']});
  assert.equal(selected.stats.orderCount,2);
  assert.equal(selected.stats.purchaseQty,110);
  assert.equal(selected.stats.deliveredQty,40);
  assert.equal(selected.stats.remainingQty,70);
  assert.deepEqual(selected.orders.rows.map(row=>row[5]),['CGDD0001','CGDD2']);
  assert.deepEqual(selected.receipts,all.receipts);assert.deepEqual(selected.deliveries,all.deliveries);
  for(const [creators,count] of [[[],0],[['徐英'],1],[['（空白）'],1]]){
    const result=run(input,{orderCreators:creators});
    assert.equal(result.stats.orderCount,count);
    assert.deepEqual(result.receipts,all.receipts);assert.deepEqual(result.deliveries,all.deliveries);
    assert.equal(result.deliveries.rows[0][18],'按期');
  }
  assert.equal(run(input,{month:'2026-10',orderCreators:['徐英']}).stats.purchaseQty,30);
  for(const value of ['李奇',0,{},[null],[1]])assert.throws(()=>run(input,{orderCreators:value}),/创建人筛选/);
  assert.equal(C.HEADERS.orders.length,13);
});

test('采购履约分类覆盖16名确认人员，精确姓名不模糊匹配，空白不按运营推断', () => {
  const names=['操思敏','孙立柱','徐英','邢芳芳','李奇','陈燕','赵豪杰','胡婷婷','张忠博','陈晨','邱婷婷','耿梦杰','刘怡','罗亦周','邹迪','苏妮'];
  assert.deepEqual(C.DEFAULT_FULFILLMENT_CREATORS,names);
  const input={receipts:[],orders:[
    ...names.map((name,i)=>({'创建人':name,'单据编号':'CGDD'+i,'采购数量':i+1})),
    {'创建人':' 李奇 ','单据编号':'CGDD16','采购数量':17},
    {'创建人':'李 奇','单据编号':'CGDD17','采购数量':18},
    {'创建人':'李奇（代理）','单据编号':'CGDD18','采购数量':19},
    {'创建人':'其他人员','单据编号':'CGDD19','采购数量':20},
    {'创建人':'','单据编号':'CGDD20','采购数量':21,'运营':'李奇'}
  ]};
  const all=run(input);
  assert.deepEqual(all.filters.orderCreatorGroups,['采购履约','非采购履约','（空白）']);
  const fulfillment=run(input,{orderCreatorGroups:['采购履约']});
  assert.equal(fulfillment.stats.orderCount,17);
  assert.equal(fulfillment.stats.purchaseQty,153);
  assert.deepEqual(fulfillment.orders.rows.map(row=>row[5]),Array.from({length:17},(_,i)=>'CGDD'+i));
  const other=run(input,{orderCreatorGroups:['非采购履约']});
  assert.equal(other.stats.orderCount,3);assert.equal(other.stats.purchaseQty,57);
  const blank=run(input,{orderCreatorGroups:['（空白）']});
  assert.equal(blank.stats.orderCount,1);assert.equal(blank.stats.purchaseQty,21);
  assert.equal(fulfillment.stats.orderCount+other.stats.orderCount+blank.stats.orderCount,all.stats.orderCount);
  assert.equal(fulfillment.stats.purchaseQty+other.stats.purchaseQty+blank.stats.purchaseQty,all.stats.purchaseQty);
  const duplicate=run(input,{orderCreatorGroups:['采购履约','非采购履约','采购履约']});
  assert.equal(duplicate.stats.orderCount,20);assert.equal(duplicate.stats.purchaseQty,210);
  for(const value of [null,undefined])assert.deepEqual(run(input,{orderCreatorGroups:value}),all);
  assert.deepEqual(run(input,{orderCreatorGroups:all.filters.orderCreatorGroups}),all);
  assert.deepEqual(run({orders:[],receipts:[]}).filters.orderCreatorGroups,['采购履约','非采购履约']);
  assert.deepEqual(run({orders:[]}).filters.orderCreatorGroups,['采购履约','非采购履约','待核对']);
  assert.deepEqual(run({orders:[{'创建人':'李奇'}]}).filters.orderCreatorGroups,['采购履约','非采购履约']);
});

test('创建人候选随采购履约分类及名单联动，不受月份状态或已选创建人限制', () => {
  const input={orders:[
    {'创建人':'李奇'},
    {'创建人':'外部甲','单据编号':'CG2'},
    {'创建人':'徐英','单据编号':'CG3','单据状态':'创建','采购日期':'2026/10/31'},
    {'创建人':'','单据编号':'CG4'},
    {'创建人':'外部乙','单据编号':'CG5'},
    {'创建人':'李奇','单据编号':'CG6'}
  ]};
  const all=['李奇','外部甲','徐英','（空白）','外部乙'];
  const candidates=options=>run(input,options).filters.orderCreators;
  for(const groups of [null,undefined])assert.deepEqual(candidates({orderCreatorGroups:groups}),all);
  for(const [groups,expected] of [
    [[],[]],
    [['采购履约'],['李奇','徐英']],
    [['非采购履约'],['外部甲','外部乙']],
    [['（空白）'],['（空白）']],
    [['待核对'],[]],
    [['非采购履约','采购履约','采购履约'],['李奇','外部甲','徐英','外部乙']],
    [['（空白）','采购履约','待核对'],['李奇','徐英','（空白）']],
    [['采购履约','非采购履约','（空白）','待核对'],all]
  ])assert.deepEqual(candidates({orderCreatorGroups:groups}),expected);
  const options={orderCreatorGroups:['采购履约'],month:'2026-12',orderStatuses:[],orderCreators:['外部甲']};
  assert.deepEqual(candidates(options),['李奇','徐英']);
  assert.deepEqual(candidates({...options,fulfillmentCreators:['外部甲','李奇','外部甲']}),['李奇','外部甲']);
  assert.deepEqual(candidates({...options,fulfillmentCreators:[]}),[]);
  const selected=run(input,{orderCreatorGroups:['采购履约'],orderCreators:['李奇'],orderStatuses:['已审核']});
  assert.equal(selected.stats.orderCount,2);assert.equal(selected.stats.purchaseQty,200);
  assert.deepEqual(selected.receipts,run(input).receipts);assert.deepEqual(selected.deliveries,run(input).deliveries);
});

test('采购履约分类与创建人状态月份相交，分类空选同时清空三表', () => {
  const input={orders:[
    {'创建人':'李奇'},
    {'创建人':'其他人员','单据编号':'CGDD2','采购数量':10},
    {'创建人':'李奇','单据编号':'CGDD3','采购数量':20,'单据状态':'创建'},
    {'创建人':'徐英','单据编号':'CGDD4','采购数量':30},
    {'创建人':'李奇','单据编号':'CGDD5','采购数量':40,'采购日期':'2026/10/31'}
  ]};
  const all=run(input);
  const options={orderCreatorGroups:['采购履约'],orderCreators:['李奇'],orderStatuses:['已审核']};
  const selected=run(input,options);
  assert.deepEqual(selected.orders.rows.map(row=>row[5]),['CGDD0001']);
  assert.equal(selected.stats.purchaseQty,100);
  assert.deepEqual(selected.receipts,all.receipts);assert.deepEqual(selected.deliveries,all.deliveries);
  for(const groups of [[],['非采购履约']]){
    const result=run(input,{...options,orderCreatorGroups:groups});
    assert.equal(result.stats.orderCount,0);assert.equal(result.stats.purchaseQty,0);
    assert.deepEqual(result.receipts.rows,[]);assert.deepEqual(result.deliveries.rows,[]);
    assert.equal(result.stats.receiptQty,0);
  }
  assert.equal(run(input,{...options,month:'2026-10'}).stats.purchaseQty,40);
  for(const value of ['采购履约',0,{},[null],[1]])assert.throws(()=>run(input,{orderCreatorGroups:value}),/采购履约分类筛选/);
  assert.equal(C.HEADERS.orders.length,13);
});

test('采购履约名单新增或移除人员同步改变三表，名单去重及去首尾空格不改变数量，错误名单明确报错', () => {
  const input={receipts:[{}, {'单据编号':'RK2','订单单号':'CGDD2','实收数量':10}],orders:[
    {'创建人':'李奇'},
    {'创建人':'新同事','单据编号':'CGDD2','采购数量':10},
    {'创建人':'新 同事','单据编号':'CGDD3','采购数量':20},
    {'创建人':'','单据编号':'CGDD4','采购数量':30}
  ]};
  const all=run(input),options={orderCreatorGroups:['采购履约']};
  assert.equal(run(input,options).stats.purchaseQty,100);
  const added=run(input,{...options,fulfillmentCreators:[...C.DEFAULT_FULFILLMENT_CREATORS,' 新同事 ','新同事']});
  assert.equal(added.stats.orderCount,2);assert.equal(added.stats.purchaseQty,110);
  assert.equal(added.stats.receiptCount,2);assert.equal(added.stats.receiptQty,50);
  assert.deepEqual(added.receipts,all.receipts);assert.deepEqual(added.deliveries,all.deliveries);
  const removed=run(input,{...options,fulfillmentCreators:['新同事']});
  assert.deepEqual(removed.orders.rows.map(row=>row[5]),['CGDD2']);
  assert.deepEqual(removed.receipts.rows.map(row=>row[5]),['CGDD2']);
  assert.deepEqual(removed.deliveries.rows.map(row=>row[5]),['CGDD2']);
  assert.equal(removed.stats.receiptQty,10);
  const noMembers=run(input,{...options,fulfillmentCreators:[]});
  assert.equal(noMembers.stats.orderCount,0);assert.equal(noMembers.stats.receiptCount,0);assert.equal(noMembers.deliveries.rows.length,0);
  assert.equal(run(input,{orderCreatorGroups:['非采购履约'],fulfillmentCreators:[]}).stats.orderCount,3);
  assert.equal(run(input,{orderCreatorGroups:['（空白）'],fulfillmentCreators:[]}).stats.orderCount,1);
  assert.deepEqual(run(input,{fulfillmentCreators:undefined}),all);
  for(const value of [null,'李奇',0,{},[null],[1],[''],['  ']])assert.throws(()=>run(input,{fulfillmentCreators:value}),/采购履约人员名单/);
  assert.equal(C.DEFAULT_FULFILLMENT_CREATORS.length,16);
});

test('入库履约分类关联全部订单，同类多候选可归类，跨类空白冲突及无关联独立待核对', () => {
  const candidate=(number,creator)=>({'单据编号':number,'创建人':creator,'采购日期':'2026/10/31','单据状态':'创建'});
  const input={
    orders:[candidate('CG1','李奇'),candidate('CG1','徐英'),candidate('CG2','其他甲'),candidate('CG2','其他乙'),candidate('CG3','李奇'),candidate('CG3','其他甲'),candidate('CG4',''),candidate('CG4',''),candidate('CG5',''),candidate('CG5','李奇')],
    receipts:[
      ...Array.from({length:6},(_,i)=>({'单据编号':'RK'+(i+1),'订单单号':'CG'+(i+1),'实收数量':i+1})),
      {'单据编号':'RK7','订单单号':'CG1','供应商':'不同供应商','实收数量':7},
      {'单据编号':'RK8','订单单号':'CG1','物料编码':'不同物料','实收数量':8}
    ]
  };
  const all=run(input,{orderStatuses:[],orderCreators:[]});
  assert.equal(all.stats.orderCount,0);
  assert.equal(all.stats.receiptCount,8);assert.equal(all.stats.receiptQty,36);
  assert.deepEqual(all.filters.orderCreatorGroups,['采购履约','非采购履约','（空白）','待核对']);
  const expected=[['采购履约',['RK1'],1],['非采购履约',['RK2'],2],['（空白）',['RK4'],4],['待核对',['RK3','RK5','RK6','RK7','RK8'],29]];
  let totalCount=0,totalQty=0;
  for(const [group,numbers,qty] of expected){
    const result=run(input,{orderCreatorGroups:[group],orderCreators:[],orderStatuses:[]});
    assert.equal(result.stats.orderCount,0);
    assert.deepEqual(result.receipts.rows.map(row=>row[6]),numbers);
    assert.deepEqual(result.deliveries.rows.map(row=>row[6]),numbers);
    assert.equal(result.stats.receiptQty,qty);
    totalCount+=result.stats.receiptCount;totalQty+=result.stats.receiptQty;
  }
  assert.equal(totalCount,all.stats.receiptCount);assert.equal(totalQty,all.stats.receiptQty);
  const issuesByNumber=Object.fromEntries(all.deliveries.rows.map(row=>[row[6],row[19]]));
  assert.match(issuesByNumber.RK1,/创建人不一致/);assert.match(issuesByNumber.RK2,/创建人不一致/);assert.equal(issuesByNumber.RK4,'');
  for(const number of ['RK3','RK5'])assert.match(issuesByNumber[number],/采购履约分类不一致[\s\S]*receipts.xlsx \/ Sheet1 第 \d+ 行[\s\S]*orders.xlsx \/ Sheet1 第 \d+ 行/);
  for(const number of ['RK6','RK7','RK8']){
    assert.equal((issuesByNumber[number].match(/未找到采购订单号/g)||[]).length,1);
    assert.doesNotMatch(issuesByNumber[number],/采购履约分类不一致/);
  }
  const selectedAll=run(input,{orderCreatorGroups:all.filters.orderCreatorGroups,orderCreators:[],orderStatuses:[]});
  assert.deepEqual(selectedAll,all);
  const dynamic=run(input,{orderCreatorGroups:['采购履约'],fulfillmentCreators:['李奇','徐英','其他甲','其他乙']});
  assert.deepEqual(dynamic.deliveries.rows.map(row=>row[6]),['RK1','RK2','RK3']);
  assert.equal(dynamic.stats.receiptQty,6);
  assert.deepEqual(run(input,{orderCreatorGroups:['采购履约','采购履约']}).receipts,run(input,{orderCreatorGroups:['采购履约']}).receipts);
});

test('仓库多选按OR筛选，可全选或空选，与月份和审核状态叠加且不影响采购', async () => {
  const input={
    receipts:[
      {},
      {'单据编号':'RK2','仓库':'材料仓','实收数量':30,'单据类型':'销售公司内部交易采购入库单'},
      {'单据编号':'RK3','仓库':'样品仓','实收数量':9},
      {'单据编号':'RK4','仓库':'材料仓','实收数量':6,'单据状态':'审核中'},
      {'单据编号':'RK5','实收数量':5,'入库日期':'2026/10/31'},
      {'单据编号':'RK6','仓库':'材料仓','实收数量':8,'入库日期':'2026/12/1'}
    ],
    warehouses:[{}, {'金蝶名称':'材料仓','仓库类型':'生产材料仓'}, {'金蝶名称':'样品仓','仓库类型':'样品仓'}]
  };
  const all=run(input), implicitAll=run(input,{warehouseTypes:undefined});
  assert.equal(all.stats.receiptQty,85);
  assert.deepEqual(implicitAll,all);
  assert.deepEqual(run(input,{warehouseTypes:all.filters.warehouseTypes}).stats,all.stats);
  const selected=run(input,{warehouseTypes:['采购&交易入库仓','生产材料仓','采购&交易入库仓']});
  assert.equal(selected.stats.receiptCount,3);
  assert.equal(selected.stats.receiptQty,76);
  assert.deepEqual(selected.deliveries.rows.map(row=>row[6]),['CGRK0001','RK2','RK4']);
  assert.deepEqual(selected.orders,all.orders);
  const approved=run(input,{warehouseTypes:['采购&交易入库仓','生产材料仓'],receiptStatus:'已审核'});
  assert.equal(approved.stats.receiptCount,2);
  assert.equal(approved.stats.receiptQty,70);
  assert.equal(approved.stats.purchaseReceiptQty,40);
  assert.equal(approved.stats.internalReceiptQty,30);
  const empty=run(input,{warehouseTypes:[]});
  assert.equal(empty.stats.receiptCount,0);
  assert.equal(empty.stats.receiptQty,0);
  assert.deepEqual(empty.receipts.rows,[]);
  assert.deepEqual(empty.deliveries.rows,[]);
  assert.deepEqual(empty.orders,all.orders);
  for(const warehouseTypes of ['采购&交易入库仓',[null],[1]]) assert.throws(()=>run(input,{warehouseTypes}),/仓库类型筛选/);
  const Export=require('../kingdee-purchase-export.js');
  for(const result of [approved,empty]){
    const bytes=await Export(result), b=X.read(bytes,{type:'array',cellNF:true});
    const orderRows=exportedRows(b.Sheets.采购订单汇总,'orders');
    const receiptRows=exportedRows(b.Sheets.采购入库汇总,'receipts');
    const deliveries=X.utils.sheet_to_json(b.Sheets.交付情况,{header:1,raw:true}).slice(1);
    assert.deepEqual(orderRows,result.orders.rows);
    assert.deepEqual(receiptRows,result.receipts.rows);
    assert.deepEqual(deliveries.map(row=>row[6]),result.deliveries.rows.map(row=>row[6]));
    assert.equal(receiptRows.reduce((sum,row)=>sum+row[13],0),result.stats.purchaseReceiptQty);
    assert.equal(receiptRows.reduce((sum,row)=>sum+row[14],0),result.stats.internalReceiptQty);
    for(const row of deliveries){
      assert(['采购&交易入库仓','生产材料仓'].includes(row[10]));
      assert(['测试入库仓','材料仓'].includes(row[11]));
      assert.equal(row.length,20);
    }
  }
});

test('采购入库汇总按仓库名称分行，同类型不同仓库不合并，空仓保持空白且总量不变', () => {
  const result=run({
    warehouses:[{}, {'金蝶名称':'另一个入库仓','仓库类型':'采购&交易入库仓'}],
    receipts:[{}, {'单据编号':'CGRK0001','实收数量':5}, {'单据编号':'RK3','仓库':'另一个入库仓','实收数量':30,'单据类型':'销售公司内部交易采购入库单'}, {'单据编号':'RK4','仓库':'','实收数量':7}]
  });
  assert.equal(result.receipts.rows.length,3);
  assert(result.receipts.rows.every(row=>row.length===15));
  const byWarehouse=Object.fromEntries(result.receipts.rows.map(row=>[row[12],row]));
  assert.equal(byWarehouse['测试入库仓'][11],'采购&交易入库仓');
  assert.equal(byWarehouse['另一个入库仓'][11],'采购&交易入库仓');
  assert.deepEqual(byWarehouse['测试入库仓'].slice(13),[45,0]);
  assert.deepEqual(byWarehouse['另一个入库仓'].slice(13),[0,30]);
  assert.equal(byWarehouse[''][12],'');
  assert.deepEqual(byWarehouse[''].slice(13),[7,0]);
  assert.equal(result.stats.receiptCount,4);
  assert.equal(result.stats.purchaseReceiptQty,52);
  assert.equal(result.stats.internalReceiptQty,30);
  assert.equal(result.stats.receiptQty,82);
  assert.equal(result.receipts.rows.reduce((sum,row)=>sum+row[13]+row[14],0),82);
  assert.equal(result.deliveries.rows.length,4);
  assert(result.deliveries.rows.every(row=>row.length===20));
  assert.deepEqual(result.deliveries.rows.map(row=>row[11]),['测试入库仓','测试入库仓','另一个入库仓','']);
  assert.deepEqual(result.deliveries.rows.map(row=>row[16]),[40,5,30,7]);
});

test('按订单号加物料加供应商关联，逐次入库分别判断交期，不重复计入', () => {
  const result = run({
    orders:[{}, {'物料编码':'00234','交货日期':'2026/11/10','运营':'运营乙'}],
    receipts:[{}, {'单据编号':'CGRK0002','入库日期':'2026/11/15'}, {'单据编号':'CGRK0003','入库日期':'2026/11/17'}, {'单据编号':'CGRK0004','物料编码':'00234','入库日期':'2026/11/12','SKU':'SKU-02'}]
  });
  assert.deepEqual(result.deliveries.rows.map(row => [row[2],row[17],row[18]]), [['运营甲',0,'按期'],['运营甲',0,'按期'],['运营甲',2,'逾期'],['运营乙',2,'逾期']]);
  assert.equal(result.stats.receiptCount,4);
  assert.equal(result.stats.receiptQty,160);
});

test('相同订单重复行不重复入库，多交期按最晚日期判断且归属一致仍保留', () => {
  const same = run({orders:[{},{}]});
  assert.equal(same.stats.purchaseQty,200);
  assert.equal(same.stats.receiptQty,40);
  assert.equal(same.deliveries.rows.length,1);
  assert.equal(same.deliveries.rows[0][18],'按期');
  const conflict = run({orders:[{}, {'交货日期':'2026/11/20'}]});
  assert.equal(conflict.stats.receiptQty,40);
  assert.equal(conflict.deliveries.rows[0][1],'海外事业一部');
  assert.equal(conflict.deliveries.rows[0][2],'运营甲');
  assert.equal(conflict.deliveries.rows[0][15],'2026-11-15\n2026-11-20');
  assert.equal(conflict.deliveries.rows[0][17],0);
  assert.equal(conflict.deliveries.rows[0][18],'按期');
  assert.equal(conflict.deliveries.rows[0][19],'');
});

test('多交期取最晚日期判断按期及逾期天数，含当天、跨年、缺失和异常边界',async()=>{
 const orders=[{'交货日期':'2027-01-02'},{'交货日期':'2026-12-25'},{'交货日期':'2027-01-02'}];
 const receipts=['2026-12-24','2026-12-31','2027-01-02','2027-01-03'].map((date,i)=>({'单据编号':'RK'+i,'入库日期':date}));
 const result=run({orders,receipts},{months:['2026-12','2027-01']});
 assert.deepEqual(result.deliveries.rows.map(row=>row.slice(17,19)),[[0,'按期'],[0,'按期'],[0,'按期'],[1,'逾期']]);
 assert(result.deliveries.rows.every(row=>row[15]==='2026-12-25\n2027-01-02' && row[19]===''));
 assert.equal(result.stats.receiptQty,160);assert.equal(result.deliveries.rows.length,4);
 for(const deadline of ['', '无法识别', '2027-02-30']){
  const incomplete=run({orders:[{}, {'交货日期':deadline}]});
  assert.equal(incomplete.deliveries.rows[0][17],'');assert.equal(incomplete.deliveries.rows[0][18],'待核对');
  assert.match(incomplete.deliveries.rows[0][19],/交货日期缺失或无法识别/);
 }
 const negative=run({orders:[{}, {'交货日期':'2026-11-20'}],receipts:[{'实收数量':-1}]}).deliveries.rows[0];
 assert.equal(negative[16],-1);assert.equal(negative[17],'');assert.equal(negative[18],'待核对');
 const zero=run({orders:[{}, {'交货日期':'2026-11-20'}],receipts:[{'实收数量':0,'入库日期':'2026-11-21'}]}).deliveries.rows[0];
 assert.deepEqual(zero.slice(16,19),[0,1,'逾期']);
 const exported=X.read(await require('../kingdee-purchase-export.js')(result),{type:'array'}).Sheets['交付情况'];
 assert.equal(exported.P4.v,'2026-12-25\n2027-01-02');assert.equal(exported.R4.v,0);assert.equal(exported.S4.v,'按期');
 assert.equal(exported.R5.v,1);assert.equal(exported.S5.v,'逾期');
});

test('三表首列创建人保留唯一源值，不同创建人的采购不能合并，入库歧义不任取', () => {
  const order=(number,creator)=>({'单据编号':number,'创建人':creator});
  const input={
    orders:[order('CG1','李奇'),order('CG1','李奇'),order('CG2','李奇'),order('CG2','徐英'),order('CG3',''),order('CG4','李奇'),order('CG4',''),order('CG6','李奇'),order('CG6','李 奇')],
    receipts:Array.from({length:6},(_,i)=>({'单据编号':'RK'+(i+1),'订单单号':'CG'+(i+1),'实收数量':(i+1)*10}))
  };
  const result=run(input);
  assert.deepEqual(result.errors,[]);
  assert.equal(result.stats.orderCount,9);assert.equal(result.stats.purchaseQty,900);
  assert.equal(result.orders.rows.length,8);
  assert.deepEqual(result.orders.rows.filter(row=>row[5]==='CG1').map(row=>[row[0],row[10]]),[['李奇',200]]);
  assert.deepEqual(result.orders.rows.filter(row=>row[5]==='CG2').map(row=>row[0]),['李奇','徐英']);
  assert.deepEqual(result.orders.rows.filter(row=>row[5]==='CG6').map(row=>row[0]),['李奇','李 奇']);
  assert.deepEqual(result.receipts.rows.map(row=>row[0]),['李奇','','','','','']);
  assert.deepEqual(result.deliveries.rows.map(row=>row[0]),['李奇','','','','','']);
  assert.equal(result.stats.receiptCount,6);assert.equal(result.stats.receiptQty,210);
  assert(result.orders.rows.every(row=>row.length===13));
  assert(result.receipts.rows.every(row=>row.length===15));
  assert(result.deliveries.rows.every(row=>row.length===20));
  const byNumber=Object.fromEntries(result.deliveries.rows.map(row=>[row[6],row]));
  assert.equal(byNumber.RK1[19],'');assert.equal(byNumber.RK3[19],'');
  for(const number of ['RK2','RK4','RK6']){
    assert.match(byNumber[number][19],/创建人不一致，已留空[\s\S]*入库来源：[\s\S]*订单来源：/);
    assert.equal(byNumber[number][18],'按期');
  }
  assert.match(byNumber.RK5[19],/未找到采购订单号/);
  const fulfilled=run(input,{orderCreatorGroups:['采购履约']});
  assert.deepEqual(fulfilled.deliveries.rows.map(row=>row[6]),['RK1','RK2']);
  assert.equal(fulfilled.deliveries.rows[1][0],'');
  const inputs={orders:source('orders'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  delete inputs.orders.rows[0].creator;
  const rawMissing=C.build(inputs,{month:'2026-11'});
  for(const kind of ['orders','receipts','deliveries'])assert.equal(rawMissing[kind].rows[0][0],'');
});

test('采购组织按表头定位，旧文件缺列可用且提示来源，公式异常继续阻止使用', () => {
  const shifted=book('orders',[{'采购组织':'组织甲'}],[...headers.orders].reverse());
  const before=JSON.stringify(shifted),parsed=C.readSource(shifted,'orders','组织移位.xlsx');
  assert.equal(parsed.rows[0].organization,'组织甲');assert.deepEqual(parsed.errors,[]);assert.deepEqual(parsed.warnings,[]);
  assert.equal(JSON.stringify(shifted),before);
  const old=C.readSource(book('orders',[{},{}],headers.orders.filter(h=>h!=='采购组织')),'orders','旧订单.xlsx');
  assert.deepEqual(old.errors,[]);assert.deepEqual(old.rows.map(row=>row.organization),['','']);
  assert.equal(old.warnings.length,1);assert.match(old.warnings[0],/旧订单.xlsx \/ Sheet1 第 1 行.*缺少“采购组织”列.*留空.*重新上传/);
  const inputs={orders:old,receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  const result=C.build(inputs,{month:'2026-11'});
  for(const kind of ['orders','receipts','deliveries'])assert.equal(result[kind].rows[0][3],'');
  const b=book('orders');
  for(const cell of [{t:'e',v:23},{t:'s',f:'A99'},{t:'s',f:'A99',v:''}]){
    valueCell(b,'orders','采购组织',2,cell);
    assert.match(C.readSource(b,'orders','组织错误.xlsx').errors.join(' '),/组织错误.xlsx \/ Sheet1 第 2 行 E2（采购组织）.*公式/);
  }
  valueCell(b,'orders','采购组织',2,{t:'s',f:'A99',v:'组织乙'});
  const cached=C.readSource(b,'orders','组织有效.xlsx');
  assert.deepEqual(cached.errors,[]);assert.equal(cached.rows[0].organization,'组织乙');
});

test('三表供应商前为采购组织，不同组织的采购分开，入库仅取唯一关联组织且数量不变', () => {
  const order=(number,organization)=>({'单据编号':number,'采购组织':organization,'创建人':'李奇'});
  const input={
    orders:[order('CG1','组织甲'),order('CG1','组织甲'),order('CG2','组织甲'),order('CG2','组织乙'),order('CG3',''),order('CG4','组织甲'),order('CG4','')],
    receipts:Array.from({length:5},(_,i)=>({'单据编号':'RK'+(i+1),'订单单号':'CG'+(i+1),'实收数量':(i+1)*10}))
  };
  const result=run(input);
  assert.deepEqual(result.errors,[]);
  assert.equal(result.stats.orderCount,7);assert.equal(result.stats.purchaseQty,700);assert.equal(result.orders.rows.length,6);
  assert.deepEqual(result.orders.rows.filter(row=>row[5]==='CG1').map(row=>[row[3],row[10]]),[['组织甲',200]]);
  assert.deepEqual(result.orders.rows.filter(row=>row[5]==='CG2').map(row=>row[3]),['组织甲','组织乙']);
  assert.deepEqual(result.receipts.rows.map(row=>row[3]),['组织甲','','','','']);
  assert.deepEqual(result.deliveries.rows.map(row=>row[3]),['组织甲','','','','']);
  assert.equal(result.stats.receiptCount,5);assert.equal(result.stats.receiptQty,150);
  const notes=Object.fromEntries(result.deliveries.rows.map(row=>[row[6],row]));
  assert.equal(notes.RK1[19],'');assert.equal(notes.RK3[19],'');
  for(const number of ['RK2','RK4']){
    assert.match(notes[number][19],/采购组织不一致，已留空[\s\S]*入库来源：[\s\S]*订单来源：/);
    assert.equal(notes[number][18],'按期');assert.equal(notes[number][0],'李奇');
  }
  assert.match(notes.RK5[19],/未找到采购订单号/);
  const selected=run(input,{orderCreatorGroups:['采购履约']});
  assert.equal(selected.stats.orderCount,7);assert.equal(selected.stats.receiptCount,4);
  assert.deepEqual(selected.deliveries.rows.map(row=>row[6]),['RK1','RK2','RK3','RK4']);
  assert.deepEqual(C.HEADERS.orders.slice(0,6),['创建人','事业部','运营','采购组织','供应商','采购订单号']);
  const inputs={orders:source('orders'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  delete inputs.orders.rows[0].organization;
  const rawMissing=C.build(inputs,{month:'2026-11'});
  for(const kind of ['orders','receipts','deliveries'])assert.equal(rawMissing[kind].rows[0][3],'');
});

test('归属冲突只留空冲突字段，同一明确交期仍可判断；编号物料供应商未匹配不猜测', () => {
  const conflict = run({orders:[{}, {'运营':'运营乙','事业部':'国内事业部'}]});
  assert.equal(conflict.deliveries.rows[0][1],'');
  assert.equal(conflict.deliveries.rows[0][2],'');
  assert.equal(conflict.deliveries.rows[0][18],'按期');
  assert.match(conflict.deliveries.rows[0][19],/事业部|运营/);
  assert.equal(conflict.stats.receiptQty,40);
  for (const extra of [{'订单单号':'CGDD其他'},{'物料编码':'其他编码'},{'供应商':'另一家供应商'}]) {
    const result = run({receipts:[extra]});
    assert.equal(result.deliveries.rows[0][1],'');
    assert.equal(result.deliveries.rows[0][18],'待核对');
    assert.equal(result.stats.receiptQty,40);
    assert.match(result.deliveries.rows[0][19],/订单|关联/);
  }
});

test('采购分工优先产品线明细，只按正确编码补SKU，入库原SKU保留且缺失维度可唯一回填', () => {
  const b = book('division',[{'SKU':'维度SKU'}]);
  X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers.division,['00123','旧表SKU']]),'整理');
  const inputs = {orders:source('orders'),receipts:source('receipts'),warehouses:source('warehouses'),division:C.readSource(b,'division','分工.xlsx')};
  const result=C.build(inputs,{month:'2026-11'});
  assert.equal(result.orders.rows[0][8],'维度SKU');
  assert.equal(result.receipts.rows[0][9],'SKU-01');
  const fallback=run({division:[]});
  assert.equal(fallback.orders.rows[0][8],'SKU-01');
  const collision=run({division:[{'SKU':'甲'},{'SKU':'乙'}]});
  assert.equal(collision.orders.rows[0][8],'');
  assert.match(issues(collision),/SKU/);
});

test('前导零与业务文本保留，按不同事业部运营分别汇总，空运营不用创建人替代', () => {
  const result=run({orders:[{}, {'事业部':'国内事业部'}, {'运营':'运营乙'}, {'运营':''}]});
  assert.equal(result.orders.rows.length,4);
  assert(result.orders.rows.every(row=>row[7]==='00123'));
  assert(result.orders.rows.some(row=>row[2]===''));
  assert(!result.orders.rows.some(row=>row[2]==='采购员'));
  const b=book('orders');valueCell(b,'orders','物料编码',2,{t:'n',v:123,z:'00000'});
  const inputs={orders:C.readSource(b,'orders','带格式编码.xlsx'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  assert.equal(C.build(inputs,{month:'2026-11'}).orders.rows[0][7],'00123');
});

test('小数量精度及明确0保留，单号相同的重复记录各自计数', () => {
  const result=run({orders:[{'采购数量':.1,'累计入库数量':0,'剩余入库数量':.1},{'采购数量':.2,'累计入库数量':0,'剩余入库数量':.2},{'采购数量':0,'累计入库数量':0,'剩余入库数量':0}], receipts:[{'实收数量':.1},{'实收数量':.2},{'实收数量':0}]});
  assert.equal(result.stats.orderCount,3);
  assert.equal(result.orders.rows[0][10],.3);
  assert.equal(result.orders.rows[0][11],0);
  assert.equal(result.orders.rows[0][12],.3);
  assert.equal(result.stats.receiptCount,3);
  assert.deepEqual(result.receipts.rows[0].slice(13),[.3,0]);
});

test('原生Excel日期、1904日期系统、日期对象均按实际日判断，非法日期不归入月份', () => {
  for (const date1904 of [false,true]) {
    const b=book('orders'), start=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
    b.Workbook={WBProps:{date1904}};
    valueCell(b,'orders','采购日期',2,{t:'n',v:(Date.UTC(2026,10,1)-start)/86400000,z:'yyyy-mm-dd'});
    valueCell(b,'orders','交货日期',2,{t:'n',v:(Date.UTC(2026,10,15)-start)/86400000,z:'yyyy-mm-dd'});
    const result=C.build({orders:C.readSource(b,'orders','日期.xlsx'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
    assert.equal(result.stats.orderCount,1);
    assert.equal(result.orders.rows[0][6],'2026-11-01');
    assert.equal(result.deliveries.rows[0][15],'2026-11-15');
  }
  const b=book('receipts');valueCell(b,'receipts','入库日期',2,{t:'d',v:new Date('2026-11-17T00:00:00Z')});
  const typed=C.build({orders:source('orders'),receipts:C.readSource(b,'receipts','日期.xlsx'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  assert.equal(typed.deliveries.rows[0][14],'2026-11-17');
  assert.equal(typed.deliveries.rows[0][17],2);
  const invalid=run({orders:[{'采购日期':'2026-11-31'}]});
  assert.equal(invalid.stats.orderCount,0);
  assert.match(issues(invalid),/日期|时间/);
});

test('数量或必要公式异常不能当0，只有明确数值缓存可计算', () => {
  for (const [kind,field] of [['orders','采购数量'],['orders','累计入库数量'],['orders','剩余入库数量'],['receipts','实收数量']]) {
    for (const cell of [{t:'s',v:'不确定'},{t:'b',v:true},{t:'e',v:23},{t:'n',f:'SUM(A99:A100)'},{t:'n',v:46000,z:'yyyy-mm-dd'}]) {
      const b=book(kind);valueCell(b,kind,field,2,cell);
      const result=C.readSource(b,kind,kind+'.xlsx');
      assert(result.errors.length,kind+' '+field+' '+JSON.stringify(cell));
      assert.match(result.errors.join('\n'),/xlsx.*(Sheet1|第2行)/);
    }
  }
  for (const kind of ['orders','receipts']) {
    const field=kind==='orders'?'采购数量':'实收数量';
    const b=book(kind);valueCell(b,kind,field,2,{t:'n',f:'20*2',v:40});
    assert.deepEqual(C.readSource(b,kind,kind+'.xlsx').errors,[]);
    valueCell(b,kind,field,2,{t:'s',v:''});
    assert(C.readSource(b,kind,kind+'.xlsx').errors.length,'采购及实收数量空白不是0');
  }
});

test('仓库缺失和映射冲突不丢入库，保留核对来源', () => {
  for (const warehouses of [[],[{}, {'仓库类型':'生产材料仓'}]]) {
    const result=run({warehouses});
    assert.equal(result.stats.receiptQty,40);
    assert.equal(result.deliveries.rows.length,1);
    assert.match(issues(result),/仓库/);
    assert.match(result.deliveries.rows[0][19],/仓库/);
  }
});

test('列位置按表头读取，忽略合计及格式尾部，不依赖金蝶错误dimension且不改原内容', () => {
  const reversed=[...headers.orders].reverse(), b=book('orders',[{}, {'单据编号':'合计','物料编码':'','采购数量':1000}],reversed);
  b.Sheets.Sheet1['!ref']='A1';b.Sheets.Sheet1.XFD1048576={t:'z',s:{}};
  const before=JSON.stringify(b), parsed=C.readSource(b,'orders','原表.xlsx');
  assert.equal(parsed.rows.length,1);
  assert.deepEqual(parsed.errors,[]);
  assert.equal(JSON.stringify(b),before);
  const result=C.build({orders:parsed,receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  assert.equal(result.stats.purchaseQty,100);
});

test('缺少必要表头、重复表头和多个业务候选表不会静默取第一张', () => {
  const missing=book('orders',[],headers.orders.filter(h=>h!=='采购数量'));
  const duplicate=book('orders',[],[...headers.orders,'采购数量']);
  const multi=book('orders');X.utils.book_append_sheet(multi,X.utils.aoa_to_sheet([headers.orders,headers.orders.map(h=>defaults.orders[h]??'')]),'另一张');
  for (const b of [missing,duplicate,multi]) {
    assert.throws(() => C.readSource(b,'orders','有问题.xlsx'),/表头|缺少|多|唯一|重复/);
  }
});

test('readBook保留公式缺失缓存错误，已保存的有效公式结果正常读取', async () => {
  const b=book('orders');valueCell(b,'orders','累计入库数量',2,{t:'n',f:'20*2',v:40});
  const bytes=X.write(b,{type:'array',bookType:'xlsx'}), valid=C.readSource(await C.readBook(bytes),'orders','有效.xlsx');
  assert.deepEqual(valid.errors,[]);
  for (const suffix of ['', '<v/>']) {
    const zip=await Zip.loadAsync(bytes), path='xl/worksheets/sheet1.xml';
    let xml=await zip.file(path).async('string');
    xml=xml.replace(/<c\b[^>]*r="J2"[^>]*>[\s\S]*?<\/c>/,'<c r="J2" t="str"><f>20*2</f>'+suffix+'</c>');
    zip.file(path,xml);
    const result=C.readSource(await C.readBook(await zip.generateAsync({type:'uint8array'})),'orders','缺失缓存.xlsx');
    assert.match(result.errors.join('\n'),/J2.*公式|公式.*J2/);
  }
});


test('汇总按采购订单号和采购入库号分行，同号同物料累加并保留空白编号', async () => {
  const result=run({
    orders:[{'单据编号':'000012'}, {'单据编号':'000013'}, {'单据编号':'000012','采购数量':.25,'累计入库数量':0,'剩余入库数量':.25}],
    receipts:[
      {'单据编号':'000021','订单单号':'000012','实收数量':.1},
      {'单据编号':'000021','订单单号':'000012','实收数量':.2},
      {'单据编号':'000022','订单单号':'000012','实收数量':0},
      {'单据编号':'000021','订单单号':'000013','实收数量':5},
      {'单据编号':'000023','订单单号':'','实收数量':7}
    ]
  });
  assert.deepEqual(result.errors,[]);
  assert.equal(result.orders.rows.length,2);
  assert.deepEqual(result.orders.rows.map(r=>[r[5],...r.slice(10)]),[['000012',100.25,40,60.25],['000013',100,40,60]]);
  assert.deepEqual(result.receipts.rows.map(r=>[r[5],r[6],...r.slice(13)]),[
    ['000012','000021',.3,0],['000012','000022',0,0],['000013','000021',5,0],['','000023',7,0]
  ]);
  assert.equal(result.stats.purchaseQty,200.25);assert.equal(result.stats.receiptQty,12.3);
  const bytes=await require('../kingdee-purchase-export.js')(result), b=X.read(bytes,{type:'array',cellNF:true});
  for(const [key,name] of [['orders','采购订单汇总'],['receipts','采购入库汇总']]){
    assert.deepEqual(exportedRows(b.Sheets[name],key),result[key].rows);
    assert.equal(b.Sheets[name].F2.t,'s');assert.equal(b.Sheets[name].F2.v,'000012');
  }
  assert.equal(b.Sheets.采购入库汇总.G2.t,'s');assert.equal(b.Sheets.采购入库汇总.G2.v,'000021');
});

test('来源单号按表头读取，兼容采购入库号并保留数值格式中的前导零', () => {
  const orders=book('orders');valueCell(orders,'orders','单据编号',2,{t:'n',v:12,z:'000000'});
  const receipts=book('receipts');valueCell(receipts,'receipts','单据编号',2,{t:'n',v:21,z:'000000'});
  valueCell(receipts,'receipts','订单单号',2,{t:'n',v:12,z:'000000'});
  receipts.Sheets.Sheet1.B1={t:'s',v:'采购入库号'};
  const result=C.build({orders:C.readSource(orders,'orders'),receipts:C.readSource(receipts,'receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  assert.equal(result.orders.rows[0][5],'000012');
  assert.deepEqual(result.receipts.rows[0].slice(5,7),['000012','000021']);
  assert.equal(result.deliveries.rows[0][18],'按期');
});

test('三表保留来源供应商，汇总按供应商与日期分别分组且数量不变', () => {
  const result=run({
    orders:[{'供应商':'供应商甲','采购日期':'2026-11-01'}, {'供应商':'供应商乙','采购日期':'2026-11-01'}, {'供应商':'供应商甲','采购日期':'2026-11-02'}],
    receipts:[{'供应商':'供应商甲'}, {'供应商':'供应商乙'}, {'供应商':'供应商甲','入库日期':'2026-11-11'}, {'供应商':'','实收数量':0}]
  });
  const get=(kind,row,field)=>row[C.HEADERS[kind].indexOf(field)];
  assert.equal(result.orders.rows.length,3);assert.equal(result.receipts.rows.length,4);
  assert.deepEqual(result.orders.rows.map(r=>[get('orders',r,'供应商'),get('orders',r,'采购日期')]),[['供应商甲','2026-11-01'],['供应商乙','2026-11-01'],['供应商甲','2026-11-02']]);
  assert.deepEqual(result.receipts.rows.map(r=>[get('receipts',r,'供应商'),get('receipts',r,'入库日期')]),[['供应商甲','2026-11-10'],['供应商乙','2026-11-10'],['供应商甲','2026-11-11'],['','2026-11-10']]);
  assert.deepEqual(result.deliveries.rows.map(r=>get('deliveries',r,'供应商')),['供应商甲','供应商乙','供应商甲','']);
  assert.equal(result.stats.purchaseQty,300);assert.equal(result.stats.receiptQty,120);
});

test('汇总只取采购日期，创建日期字段不参与读取和分组，采购日期异常不使用创建日期补齐', () => {
  const build=b=>C.build({orders:C.readSource(b,'orders','采购日期测试.xlsx'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  for(const label of ['创建日期','创建时间']){
    const h=headers.orders.filter(v=>v!=='创建日期').concat(label);
    const result=build(book('orders',[{[label]:'2026/10/31 23:59:59'},{[label]:'2026/11/02 09:00:00'}],h));
    assert.equal(result.orders.rows.length,1);assert.equal(result.orders.rows[0][6],'2026-11-01');assert.equal(result.orders.rows[0][10],200);
    assert.doesNotMatch(issues(result),/创建日期|创建时间/);
  }
  const missing=build(book('orders',[{}],headers.orders.filter(v=>v!=='创建日期')));
  assert.equal(missing.orders.rows[0][6],'2026-11-01');assert.doesNotMatch(issues(missing),/创建日期|创建时间/);
  const ignored=book('orders');valueCell(ignored,'orders','创建日期',2,{t:'e',v:23});
  assert.deepEqual(build(ignored).errors,[]);
  for(const date of ['', '2026-02-30', '-', false]){
    const result=build(book('orders',[{'采购日期':date,'创建日期':'2026-11-01'}]));
    assert.equal(result.orders.rows.length,0);assert.match(issues(result),/采购日期.*为空或无法识别/);
  }
  assert.throws(()=>build(book('orders',[{}],headers.orders.filter(v=>v!=='采购日期'))),/缺少列 采购日期/);
  const b=book('orders');valueCell(b,'orders','采购日期',2,{t:'n',f:'TODAY()'});
  assert.match(build(b).errors.join(' '),/采购日期.*公式/);
});

function productInputs(lines) {
 const materials=['001','002','003','004','005','006','007','008'];
 const records={
  orders:materials.map((material,i)=>({'物料编码':material,'单据编号':'CG'+i,'采购数量':i+1,'累计入库数量':i+1,'剩余入库数量':0})),
  receipts:materials.map((material,i)=>({'物料编码':material,'订单单号':'CG'+i,'单据编号':'RK'+i,'实收数量':i+1})),
  division:materials.map(material=>({'正确物料编码':material,'SKU':'SKU'+material}))
 };
 const inputs=Object.fromEntries(Object.keys(headers).map(kind=>[kind,source(kind,records[kind]??[{}])]));
 if(lines) inputs.products=C.readSource(book('products',lines,['销售产品线','物料编码']), 'products','商品维度.xlsx');
 return inputs;
}
const productLines=()=>[
 {'物料编码':'001','销售产品线':'健康办公'},{'物料编码':'002','销售产品线':'其他配件'},
 {'物料编码':'003','销售产品线':'移位机'},{'物料编码':'004','销售产品线':''},
 {'物料编码':'006','销售产品线':'健康办公'},{'物料编码':'006','销售产品线':'轮椅'},
 {'物料编码':'007','销售产品线':'其他配件'},{'物料编码':'007','销售产品线':'健康办公'},
 {'物料编码':'008','销售产品线':'轮椅'},{'物料编码':'008','销售产品线':'移位机'}
];

test('商品分类按物料编码与销售产品线，成品、配件、空白未匹配及冲突三表一致',()=>{
 const inputs=productInputs(productLines()),snapshot=JSON.stringify(inputs),all=C.build(inputs,{month:'2026-11'});
 assert.deepEqual(all.filters.productGroups,['成品','配件','待核对']);
 assert.deepEqual([all.stats.orderCount,all.stats.receiptCount],[8,8]);
 for(const [category,codes,total] of [['配件',['001','002','007'],10],['成品',['003','008'],11],['待核对',['004','005','006'],15]]){
  const result=C.build(inputs,{month:'2026-11',productGroups:[category]});
  assert.deepEqual(result.orders.rows.map(r=>r[7]),codes);
  assert.deepEqual(result.receipts.rows.map(r=>r[8]),codes);
  assert.deepEqual(result.deliveries.rows.map(r=>r[7]),codes);
  assert.equal(result.stats.purchaseQty,total);assert.equal(result.stats.receiptQty,total);
  assert.deepEqual(result.errors,[]);
 }
 assert.match(issues(all),/销售产品线为空/);assert.match(issues(all),/商品维度未匹配/);assert.match(issues(all),/不同分类/);assert.match(issues(all),/商品维度.xlsx.*第 7 行/);
 const selected=C.build(inputs,{month:'2026-11',productGroups:['配件','成品'],warehouseTypes:[]});
 assert.equal(selected.orders.rows.length,5);assert.equal(selected.receipts.rows.length,0);assert.equal(selected.deliveries.rows.length,0);
 assert.equal(C.build(inputs,{month:'2026-11',productGroups:[]}).stats.purchaseQty,0);
 assert.equal(C.build(inputs,{month:'2026-12',productGroups:['配件']}).orders.rows.length,0);
 assert.equal(JSON.stringify(inputs),snapshot);
});

test('商品维度可选，未上传保持原范围；来源按表头读取并保留编号前导零',()=>{
 const old=productInputs(),result=C.build(old,{month:'2026-11'});
 assert.equal(result.stats.purchaseQty,36);assert.deepEqual(result.filters.productGroups,[]);assert.doesNotMatch(issues(result),/商品分类/);
 assert.throws(()=>C.build(old,{month:'2026-11',productGroups:['成品']}),/上传商品维度/);
 const b=book('products',[{'物料编码':'001','销售产品线':' 健康办公 '}],['无关','销售产品线','物料编码']);
 b.Sheets.Sheet1.C2={t:'n',v:1,z:'000'};
 const p=C.readSource(b,'products','维度.xlsx');assert.equal(p.rows[0].material,'001');assert.equal(p.rows[0].line,'健康办公');
 old.products=p;
 assert.deepEqual(C.build(old,{month:'2026-11',productGroups:['配件']}).orders.rows.map(r=>r[7]),['001']);
 assert.throws(()=>C.readSource(book('products',[],['SKU','销售产品线']),'products'),/缺少列.*物料编码/);
 X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['物料编码','销售产品线']]),'第二张');
 assert.throws(()=>C.readSource(b,'products'),/多张工作表/);
});

test('商品维度公式错误或缺少缓存阻止导出，普通空白不阻止',async()=>{
 const Export=require('../kingdee-purchase-export.js');
 for(const bad of [{t:'s',f:'A2'}, {t:'e',f:'NA()',v:42}]){
  const b=book('products',[{'物料编码':'001','销售产品线':'健康办公'}],['物料编码','销售产品线']);b.Sheets.Sheet1.B2=bad;
  const input=productInputs();input.products=C.readSource(b,'products','公式维度.xlsx');
  const result=C.build(input,{month:'2026-11'});assert.match(issues(result),/公式维度.xlsx.*B2/);assert(result.errors.length);await assert.rejects(Export(result));
 }
 const result=C.build(productInputs(productLines()),{month:'2026-11',productGroups:['配件']});
 const bytes=await Export(result),b=X.read(bytes,{type:'array',cellNF:true});
 assert.deepEqual(b.SheetNames,['采购订单汇总','采购入库汇总','交付情况']);
 for(const [name,kind] of [['采购订单汇总','orders'],['采购入库汇总','receipts'],['交付情况','deliveries']]){
  assert.deepEqual(X.utils.sheet_to_json(b.Sheets[name],{header:1})[0],C.HEADERS[kind]);
  assert.equal(X.utils.decode_range(b.Sheets[name]['!ref']).e.r,3);
 }
 assert.equal(b.Sheets.采购订单汇总.K2.z,'0');assert.equal(b.Sheets.采购订单汇总.H2.v,'001');
 assert.equal(b.Sheets.采购入库汇总.N4.v,7);assert.equal(b.Sheets.交付情况.Q4.v,7);
});

test('销售产品线其他配件含斜杠写法和售后配件均不进入成品，三表筛选及导出一致',async()=>{
 const Export=require('../kingdee-purchase-export.js');
 const lines=['健康办公','其他配件','其他/配件','其他／配件',' 其他 / 配件 ','售后配件','其他/成品','电动轮椅'];
 const records=lines.map((line,i)=>({'物料编码':String(i+1).padStart(3,'0'),'销售产品线':line}));
 const inputs=productInputs(records),finished=C.build(inputs,{month:'2026-11',productGroups:['成品']}),parts=C.build(inputs,{month:'2026-11',productGroups:['配件']});
 for(const [kind,col] of [['orders',7],['receipts',8],['deliveries',7]]){
  assert.deepEqual(finished[kind].rows.map(r=>r[col]),['007','008']);
  assert.deepEqual(parts[kind].rows.map(r=>r[col]),['001','002','003','004','005','006']);
 }
 assert.equal(finished.stats.purchaseQty,15);assert.equal(finished.stats.receiptQty,15);assert.equal(parts.stats.purchaseQty,21);
 const book=X.read(await Export(finished),{type:'array'});
 for(const [name,col] of [['采购订单汇总',7],['采购入库汇总',8],['交付情况',7]]){
  assert.deepEqual(X.utils.sheet_to_json(book.Sheets[name],{header:1}).slice(1).map(r=>r[col]),['007','008']);
 }
});

test('交付情况采购日期及多个约定交期去重升序展示，跨月订单仍参与关联且不重复入库',()=>{
 const result=run({orders:[{'采购日期':'2026-11-01','交货日期':'2026-11-20'},{'采购日期':'2026-10-31','交货日期':'2026-11-15'},{'采购日期':'2026-10-31','交货日期':'2026-11-15'}]});
 assert.equal(result.deliveries.rows.length,1);const row=result.deliveries.rows[0];
 assert.deepEqual(C.HEADERS.deliveries.slice(12),['入库分类','采购日期','入库日期','约定交货日期','入库数量','逾期天数','交付判断','核对说明']);
 assert.equal(row[13],'2026-10-31\n2026-11-01');assert.equal(row[14],'2026-11-10');assert.equal(row[15],'2026-11-15\n2026-11-20');
 assert.equal(row[16],40);assert.equal(row[17],0);assert.equal(row[18],'按期');assert.equal(row[19],'');
 assert.equal(result.stats.receiptQty,40);
 const missing=run({orders:[{'交货日期':''},{}]}).deliveries.rows[0];
 assert.equal(missing[15],'2026-11-15');assert.equal(missing[18],'待核对');
 const absent=run({orders:[]}).deliveries.rows[0];assert.equal(absent[13],'');assert.equal(absent[15],'');assert.equal(absent[18],'待核对');
 const same=run({orders:[{},{}]}).deliveries.rows[0];assert.equal(same[13],'2026-11-01');assert.equal(same[15],'2026-11-15');assert.equal(same[18],'按期');
});

test('月份支持多选及跨年非连续月份，按两类业务日期筛选，不重复累计且保留跨月关联',()=>{
 const records={orders:[{'单据编号':'CG1','采购日期':'2026-11-01'},{'单据编号':'CG2','采购日期':'2026-12-01'},{'单据编号':'CG3','采购日期':'2027-01-01'}],receipts:[{'订单单号':'CG1','入库日期':'2026-11-10'},{'订单单号':'CG2','单据编号':'RK2','入库日期':'2027-01-10'},{'订单单号':'CG3','单据编号':'RK3','入库日期':'2026-12-10'}]};
 const result=run(records,{months:['2027-01','2026-11','2027-01']});
 assert.deepEqual(result.months,['2026-11','2027-01']);assert.equal(result.month,'2026-11');
 assert.deepEqual(result.orders.rows.map(r=>r[5]),['CG1','CG3']);assert.deepEqual(result.receipts.rows.map(r=>r[5]),['CG1','CG2']);
 assert.equal(result.stats.purchaseQty,200);assert.equal(result.stats.receiptQty,80);assert.equal(result.deliveries.rows[1][13],'2026-12-01');
 assert.equal(C.filename(result.months),'2026年11月-2027年01月（2个月）金蝶采购订单和采购入库单.xlsx');
 assert.equal(C.filename(['2026-11','2026-11']),C.filename('2026-11'));
 for(const months of [[],['2026-13'],['2026-11',null],[202611],{},['0000-11']])assert.throws(()=>run(records,{months}),/有效月份/);
 assert.equal(run(records,{months:['2026-11','2027-01'],warehouseTypes:[]}).deliveries.rows.length,0);
});
