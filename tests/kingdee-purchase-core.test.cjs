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
  assert.deepEqual(C.HEADERS.orders, ['事业部','运营','供应商','采购订单号','采购日期','物料编码','SKU','名称','采购数量','交付数量','未交付数量']);
  assert.deepEqual(C.HEADERS.receipts, ['事业部','运营','供应商','采购订单号','采购入库号','入库日期','物料编码','SKU','名称','仓库类型','仓库名称','采购入库数量','内部交易入库数量']);
  assert.deepEqual(C.HEADERS.deliveries, ['事业部','运营','供应商','采购订单号','入库单号','物料编码','SKU','名称','仓库类型','仓库名称','入库分类','入库日期','约定交货日期','入库数量','逾期天数','交付判断','核对说明']);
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
  const quantities = Object.fromEntries(result.orders.rows.map(row => [row[5],row.slice(8)]));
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
  assert.equal(result.deliveries.rows[0][0], '海外事业一部');
  assert.equal(result.deliveries.rows[0][1], '运营甲');
  assert.equal(result.deliveries.rows[0][15], '按期');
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
  assert.deepEqual(blank.orders.rows.map(row=>row[3]),['CGDD3']);
  assert.deepEqual(blank.receipts.rows.map(row=>row[4]),['RK3']);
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
  assert.deepEqual(result.deliveries.rows.map(row=>row[4]),['CGRK0001','RK2']);
  assert(result.deliveries.rows.every(row=>row[0]==='海外事业一部' && row[1]==='运营甲' && row[15]==='按期'));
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
  assert.deepEqual(selected.orders.rows.map(row=>row[3]),['CGDD0001','CGDD2']);
  assert.deepEqual(selected.receipts,all.receipts);assert.deepEqual(selected.deliveries,all.deliveries);
  for(const [creators,count] of [[[],0],[['徐英'],1],[['（空白）'],1]]){
    const result=run(input,{orderCreators:creators});
    assert.equal(result.stats.orderCount,count);
    assert.deepEqual(result.receipts,all.receipts);assert.deepEqual(result.deliveries,all.deliveries);
    assert.equal(result.deliveries.rows[0][15],'按期');
  }
  assert.equal(run(input,{month:'2026-10',orderCreators:['徐英']}).stats.purchaseQty,30);
  for(const value of ['李奇',0,{},[null],[1]])assert.throws(()=>run(input,{orderCreators:value}),/创建人筛选/);
  assert.equal(C.HEADERS.orders.length,11);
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
  assert.deepEqual(selected.deliveries.rows.map(row=>row[4]),['CGRK0001','RK2','RK4']);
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
    assert.deepEqual(deliveries.map(row=>row[4]),result.deliveries.rows.map(row=>row[4]));
    assert.equal(receiptRows.reduce((sum,row)=>sum+row[11],0),result.stats.purchaseReceiptQty);
    assert.equal(receiptRows.reduce((sum,row)=>sum+row[12],0),result.stats.internalReceiptQty);
    for(const row of deliveries){
      assert(['采购&交易入库仓','生产材料仓'].includes(row[8]));
      assert(['测试入库仓','材料仓'].includes(row[9]));
      assert.equal(row.length,17);
    }
  }
});

test('采购入库汇总按仓库名称分行，同类型不同仓库不合并，空仓保持空白且总量不变', () => {
  const result=run({
    warehouses:[{}, {'金蝶名称':'另一个入库仓','仓库类型':'采购&交易入库仓'}],
    receipts:[{}, {'单据编号':'CGRK0001','实收数量':5}, {'单据编号':'RK3','仓库':'另一个入库仓','实收数量':30,'单据类型':'销售公司内部交易采购入库单'}, {'单据编号':'RK4','仓库':'','实收数量':7}]
  });
  assert.equal(result.receipts.rows.length,3);
  assert(result.receipts.rows.every(row=>row.length===13));
  const byWarehouse=Object.fromEntries(result.receipts.rows.map(row=>[row[10],row]));
  assert.equal(byWarehouse['测试入库仓'][9],'采购&交易入库仓');
  assert.equal(byWarehouse['另一个入库仓'][9],'采购&交易入库仓');
  assert.deepEqual(byWarehouse['测试入库仓'].slice(11),[45,0]);
  assert.deepEqual(byWarehouse['另一个入库仓'].slice(11),[0,30]);
  assert.equal(byWarehouse[''][10],'');
  assert.deepEqual(byWarehouse[''].slice(11),[7,0]);
  assert.equal(result.stats.receiptCount,4);
  assert.equal(result.stats.purchaseReceiptQty,52);
  assert.equal(result.stats.internalReceiptQty,30);
  assert.equal(result.stats.receiptQty,82);
  assert.equal(result.receipts.rows.reduce((sum,row)=>sum+row[11]+row[12],0),82);
  assert.equal(result.deliveries.rows.length,4);
  assert(result.deliveries.rows.every(row=>row.length===17));
  assert.deepEqual(result.deliveries.rows.map(row=>row[9]),['测试入库仓','测试入库仓','另一个入库仓','']);
  assert.deepEqual(result.deliveries.rows.map(row=>row[13]),[40,5,30,7]);
});

test('按订单号加物料加供应商关联，逐次入库分别判断交期，不重复计入', () => {
  const result = run({
    orders:[{}, {'物料编码':'00234','交货日期':'2026/11/10','运营':'运营乙'}],
    receipts:[{}, {'单据编号':'CGRK0002','入库日期':'2026/11/15'}, {'单据编号':'CGRK0003','入库日期':'2026/11/17'}, {'单据编号':'CGRK0004','物料编码':'00234','入库日期':'2026/11/12','SKU':'SKU-02'}]
  });
  assert.deepEqual(result.deliveries.rows.map(row => [row[1],row[14],row[15]]), [['运营甲',0,'按期'],['运营甲',0,'按期'],['运营甲',2,'逾期'],['运营乙',2,'逾期']]);
  assert.equal(result.stats.receiptCount,4);
  assert.equal(result.stats.receiptQty,160);
});

test('相同订单重复行信息一致只读取一次，日期冲突待核对而归属一致仍保留', () => {
  const same = run({orders:[{},{}]});
  assert.equal(same.stats.purchaseQty,200);
  assert.equal(same.stats.receiptQty,40);
  assert.equal(same.deliveries.rows.length,1);
  assert.equal(same.deliveries.rows[0][15],'按期');
  const conflict = run({orders:[{}, {'交货日期':'2026/11/20'}]});
  assert.equal(conflict.stats.receiptQty,40);
  assert.equal(conflict.deliveries.rows[0][0],'海外事业一部');
  assert.equal(conflict.deliveries.rows[0][1],'运营甲');
  assert.equal(conflict.deliveries.rows[0][12],'');
  assert.equal(conflict.deliveries.rows[0][15],'待核对');
  assert.match(conflict.deliveries.rows[0][16],/交货|交期/);
});

test('归属冲突只留空冲突字段，同一明确交期仍可判断；编号物料供应商未匹配不猜测', () => {
  const conflict = run({orders:[{}, {'运营':'运营乙','事业部':'国内事业部'}]});
  assert.equal(conflict.deliveries.rows[0][0],'');
  assert.equal(conflict.deliveries.rows[0][1],'');
  assert.equal(conflict.deliveries.rows[0][15],'按期');
  assert.match(conflict.deliveries.rows[0][16],/事业部|运营/);
  assert.equal(conflict.stats.receiptQty,40);
  for (const extra of [{'订单单号':'CGDD其他'},{'物料编码':'其他编码'},{'供应商':'另一家供应商'}]) {
    const result = run({receipts:[extra]});
    assert.equal(result.deliveries.rows[0][0],'');
    assert.equal(result.deliveries.rows[0][15],'待核对');
    assert.equal(result.stats.receiptQty,40);
    assert.match(result.deliveries.rows[0][16],/订单|关联/);
  }
});

test('采购分工优先产品线明细，只按正确编码补SKU，入库原SKU保留且缺失维度可唯一回填', () => {
  const b = book('division',[{'SKU':'维度SKU'}]);
  X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers.division,['00123','旧表SKU']]),'整理');
  const inputs = {orders:source('orders'),receipts:source('receipts'),warehouses:source('warehouses'),division:C.readSource(b,'division','分工.xlsx')};
  const result=C.build(inputs,{month:'2026-11'});
  assert.equal(result.orders.rows[0][6],'维度SKU');
  assert.equal(result.receipts.rows[0][7],'SKU-01');
  const fallback=run({division:[]});
  assert.equal(fallback.orders.rows[0][6],'SKU-01');
  const collision=run({division:[{'SKU':'甲'},{'SKU':'乙'}]});
  assert.equal(collision.orders.rows[0][6],'');
  assert.match(issues(collision),/SKU/);
});

test('前导零与业务文本保留，按不同事业部运营分别汇总，空运营不用创建人替代', () => {
  const result=run({orders:[{}, {'事业部':'国内事业部'}, {'运营':'运营乙'}, {'运营':''}]});
  assert.equal(result.orders.rows.length,4);
  assert(result.orders.rows.every(row=>row[5]==='00123'));
  assert(result.orders.rows.some(row=>row[1]===''));
  assert(!result.orders.rows.some(row=>row[1]==='采购员'));
  const b=book('orders');valueCell(b,'orders','物料编码',2,{t:'n',v:123,z:'00000'});
  const inputs={orders:C.readSource(b,'orders','带格式编码.xlsx'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')};
  assert.equal(C.build(inputs,{month:'2026-11'}).orders.rows[0][5],'00123');
});

test('小数量精度及明确0保留，单号相同的重复记录各自计数', () => {
  const result=run({orders:[{'采购数量':.1,'累计入库数量':0,'剩余入库数量':.1},{'采购数量':.2,'累计入库数量':0,'剩余入库数量':.2},{'采购数量':0,'累计入库数量':0,'剩余入库数量':0}], receipts:[{'实收数量':.1},{'实收数量':.2},{'实收数量':0}]});
  assert.equal(result.stats.orderCount,3);
  assert.equal(result.orders.rows[0][8],.3);
  assert.equal(result.orders.rows[0][9],0);
  assert.equal(result.orders.rows[0][10],.3);
  assert.equal(result.stats.receiptCount,3);
  assert.deepEqual(result.receipts.rows[0].slice(11),[.3,0]);
});

test('原生Excel日期、1904日期系统、日期对象均按实际日判断，非法日期不归入月份', () => {
  for (const date1904 of [false,true]) {
    const b=book('orders'), start=date1904?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
    b.Workbook={WBProps:{date1904}};
    valueCell(b,'orders','采购日期',2,{t:'n',v:(Date.UTC(2026,10,1)-start)/86400000,z:'yyyy-mm-dd'});
    valueCell(b,'orders','交货日期',2,{t:'n',v:(Date.UTC(2026,10,15)-start)/86400000,z:'yyyy-mm-dd'});
    const result=C.build({orders:C.readSource(b,'orders','日期.xlsx'),receipts:source('receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
    assert.equal(result.stats.orderCount,1);
    assert.equal(result.orders.rows[0][4],'2026-11-01');
    assert.equal(result.deliveries.rows[0][12],'2026-11-15');
  }
  const b=book('receipts');valueCell(b,'receipts','入库日期',2,{t:'d',v:new Date('2026-11-17T00:00:00Z')});
  const typed=C.build({orders:source('orders'),receipts:C.readSource(b,'receipts','日期.xlsx'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  assert.equal(typed.deliveries.rows[0][11],'2026-11-17');
  assert.equal(typed.deliveries.rows[0][14],2);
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
    assert.match(result.deliveries.rows[0][16],/仓库/);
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
  assert.deepEqual(result.orders.rows.map(r=>[r[3],...r.slice(8)]),[['000012',100.25,40,60.25],['000013',100,40,60]]);
  assert.deepEqual(result.receipts.rows.map(r=>[r[3],r[4],...r.slice(11)]),[
    ['000012','000021',.3,0],['000012','000022',0,0],['000013','000021',5,0],['','000023',7,0]
  ]);
  assert.equal(result.stats.purchaseQty,200.25);assert.equal(result.stats.receiptQty,12.3);
  const bytes=await require('../kingdee-purchase-export.js')(result), b=X.read(bytes,{type:'array',cellNF:true});
  for(const [key,name] of [['orders','采购订单汇总'],['receipts','采购入库汇总']]){
    assert.deepEqual(exportedRows(b.Sheets[name],key),result[key].rows);
    assert.equal(b.Sheets[name].D2.t,'s');assert.equal(b.Sheets[name].D2.v,'000012');
  }
  assert.equal(b.Sheets.采购入库汇总.E2.t,'s');assert.equal(b.Sheets.采购入库汇总.E2.v,'000021');
});

test('来源单号按表头读取，兼容采购入库号并保留数值格式中的前导零', () => {
  const orders=book('orders');valueCell(orders,'orders','单据编号',2,{t:'n',v:12,z:'000000'});
  const receipts=book('receipts');valueCell(receipts,'receipts','单据编号',2,{t:'n',v:21,z:'000000'});
  valueCell(receipts,'receipts','订单单号',2,{t:'n',v:12,z:'000000'});
  receipts.Sheets.Sheet1.B1={t:'s',v:'采购入库号'};
  const result=C.build({orders:C.readSource(orders,'orders'),receipts:C.readSource(receipts,'receipts'),division:source('division'),warehouses:source('warehouses')},{month:'2026-11'});
  assert.equal(result.orders.rows[0][3],'000012');
  assert.deepEqual(result.receipts.rows[0].slice(3,5),['000012','000021']);
  assert.equal(result.deliveries.rows[0][15],'按期');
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
    assert.equal(result.orders.rows.length,1);assert.equal(result.orders.rows[0][4],'2026-11-01');assert.equal(result.orders.rows[0][8],200);
    assert.doesNotMatch(issues(result),/创建日期|创建时间/);
  }
  const missing=build(book('orders',[{}],headers.orders.filter(v=>v!=='创建日期')));
  assert.equal(missing.orders.rows[0][4],'2026-11-01');assert.doesNotMatch(issues(missing),/创建日期|创建时间/);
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
