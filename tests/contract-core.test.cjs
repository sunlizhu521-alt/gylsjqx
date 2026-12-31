const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../contract-core.js');

test('金蝶采购订单按单据编号多选，原序保留明细，仅核对选中行的价税合计', () => {
  const list = C.purchaseOrderList([
    ['采购订单'],
    ['单据编号','供应商','采购组织','物料编码','采购数量','含税单价','价税合计','OA备货流程号'],
    ['001','甲','A','M1',2,1.5,3,'OA1'],
    ['002','乙','B','M2',1,8,8,'OA2'],
    ['003','甲','A','M3',1,0,0,'OA3'],
    ['001','甲','A','M1',2,1.5,3,'OA1'],
    ['','甲','A','M4',1,20,20,'OA4'],
    ['合计','','','',7,'',34],
  ]);
  assert.deepEqual(list.items.map(i => [i.id,i.count]), [['001',2],['002',1],['003',1]]);
  assert.deepEqual(list.missing,[7]);
  assert.equal(C.selectPurchaseOrders(list,new Set()),null);
  const selected = C.selectPurchaseOrders(list,new Set(['003','001']));
  assert.deepEqual(selected.ids,['001','003']);
  assert.deepEqual(selected.rows.map(r=>r._row),[3,5,6]);
  assert.equal(selected.sourceTotals.lower,'6.00');
  assert.equal(selected.buyer,'A');
  assert.match(C.selectPurchaseOrders(list,new Set(['001','002'])).buyerIssue,/分别生成/);
  assert.deepEqual(selected.warnings,[]);
  selected.rows[0].采购数量=50;
  assert.equal(list.table.rows[0].采购数量,2);
  assert.match(C.selectPurchaseOrders(list,new Set(['001','002'])).warnings[0],/供应商或采购组织/);
  assert.equal(C.purchaseOrderList([['单据编号','CGDD1'],['物料编码','数量'],['001',1]]),null);
});

test('合同文件名用模板供应商与订单组织的明确简称，缺少来源保留模板，未知组织不猜简称', () => {
  const name='兴佳杰&迈德斯特（＞3万）_V2.xlsx';
  for (const [buyer, expected] of [
    ['杭州国源养老科技有限公司', '国源'],
    [' 浙江迈德斯特医疗器械科技有限公司 ', '迈德斯特'],
    ['河北瑞朗德医疗器械科技集团有限公司','瑞朗德'],
    ['河北瑞朗德医疗器械科技有限公司','瑞朗德'],
    ['迈德斯特（宁波）医疗科技有限公司','迈德斯特（宁波）'],
    ['迈德斯特(宁波)医疗器械科技有限公司','迈德斯特（宁波）'],
    ['测试国源科技有限公司','测试国源科技有限公司'],
    ['', '迈德斯特'],
  ]) assert.equal(C.contractParties(name,buyer),'兴佳杰&'+expected);
  assert.equal(C.contractParties('兴佳杰＆国源（＜3万）.docx','瑞朗德','手改供应商'),'手改供应商&瑞朗德');
  assert.equal(C.contractParties('兴佳杰.xlsx','杭州国源养老科技有限公司'),'兴佳杰&国源');
});

test('合同简称去掉模板年度、金额档和版本，保留真实名称、采购主体和手填简称', () => {
  assert.equal(C.contractParties('测试智能（＜3万）-2027年度.xlsx', ''), '测试智能');
  assert.equal(C.contractParties('测试智能（≥3万）-2027年度_V1.xlsx', '浙江迈德斯特医疗器械科技有限公司'), '测试智能&迈德斯特');
  assert.equal(C.contractParties('测试（厦门）&国源（＜3万）-2028年度_V2.docx', ''), '测试（厦门）&国源');
  assert.equal(C.contractParties('测试-2027年度科技.xlsx', ''), '测试-2027年度科技');
  assert.equal(C.contractParties('测试（≥3万）-2027年度.xlsx', '', '自定-2027年度'), '自定-2027年度');
});

test('采购组织优先于采购主体，允许同单空白续行，不从另一张单借用甲方', () => {
  const list = C.purchaseOrderList([
    ['单据编号','采购主体','采购组织','物料编码','采购数量'],
    ['A','旧主体','  甲公司  ','M1',1], ['A','旧主体','','M2',2],
    ['B','旧主体','/','M3',1], ['C','旧主体','甲公司','M4',1], ['C','旧主体','乙公司','M5',1],
  ]);
  const select = (...ids) => C.selectPurchaseOrders(list,new Set(ids));
  assert.equal(select('A').buyer,'甲公司');
  assert.equal(select('B').buyer,'');
  assert.equal(select('A','B').buyer,'');
  assert.match(select('A','B').buyerIssue,/部分订单缺少采购组织/);
  assert.match(select('C').buyerIssue,/分别生成/);
  assert.equal(C.orderBuyer([['0','#N/A','#VALUE!','-','结算币别：',' ']]).buyer,'');
  const legacy = C.purchaseOrderList([['采购单号','采购主体','物料编码','数量'], ['D','旧主体','M6',2]]);
  assert.equal(C.selectPurchaseOrders(legacy,new Set(['D'])).buyer,'旧主体');
});

test('采购订单只限制所选明细行数，异常核对金额提示来源行', () => {
  const header = ['采购订单号','物料名称','数量','价税合计'];
  assert.throws(()=>C.purchaseOrderList([header,['/','商品',2,1]]),/未找到有效采购订单号/);
  const list = C.purchaseOrderList([header,['PO1','商品',1,'错误'],...Array(1000).fill(['PO2','商品',1,2])]);
  assert.match(C.selectPurchaseOrders(list,new Set(['PO1'])).warnings[0],/价税合计 第 2 行/);
  assert.equal(C.selectPurchaseOrders(list,new Set(['PO2'])).rows.length,1000);
  assert.throws(()=>C.selectPurchaseOrders(list,new Set(['PO2','PO1'])),/1000/);
});

test('备货 OA 和手选备注只合并相邻相同内容，空白与占位符不合并', () => {
  for (const field of ['OA备货流程号','备货OA号','备货0A流程编号','OA备货号','备注']) {
    if (field !== '备注') assert.ok(C.isStockOa(field));
    const rows=['001','001 ','002','001','','','/','/','003','003','003',null,'003','—','—',0,0].map(v=>({[field]:v}));
    assert.deepEqual(C.remarkRuns(rows,field),[{start:0,end:1},{start:8,end:10},{start:15,end:16}]);
  }
});

test('订单表头和明细解析保留原始顺序', () => {
  const result = C.analyzeMatrix([
    ['', ''],
    ['供应商', '数量', '备注'],
    ['甲公司', '0', ''],
    ['乙公司', '2.5', '保留'],
  ]);
  assert.deepEqual(result.headers, ['供应商', '数量', '备注']);
  assert.equal(result.rows.length, 2);
  assert.equal(result.rows[0].数量, '0');
  assert.equal(result.rows[1]._row, 4);
});

test('跳过采购合同标题行并识别真实订单表头', () => {
  const result = C.analyzeMatrix([
    ['采购合同', '', '', ''],
    ['物料编码', '物料名称', '规格型号', '数量'],
    ['MAT-001', '产品A', 'A型', '2'],
  ]);
  assert.equal(result.headerIndex, 1);
  assert.deepEqual(result.headers, ['物料编码', '物料名称', '规格型号', '数量']);
  assert.equal(result.rows[0].物料编码, 'MAT-001');
});

test('订单有序号列时按序号行生成明细并排除交货信息行', () => {
  const result = C.analyzeMatrix([
    ['合同编号：', '', '', '', '', '', '', '', '', 'CGDD015006'],
    ['序号', '物料编码', '物料名称', '', '规格型号', 'SKU', '单位', '数量', '含税单价\n(元)', '含税总金额\n(元)', '备注'],
    ['1', '2001020022', '产品A', '', '24V', '', '根', '200', '2.00', '400.00', ''],
    ['2', '2001020023', '产品B', '', '24V', '', '根', '400', '2.00', '800.00', ''],
    ['交货地点', '', '', '', '', '', '', '', '交货时间', '2026年9月30日', ''],
  ]);
  const detail = C.selectDetailRows(result.rows, result.headers, { materialCode: '错误字段' });
  assert.deepEqual(detail.map(row => row.序号), ['1', '2']);
  assert.deepEqual(detail.map(row => row._row), [3, 4]);
});

test('合同模板连续预留的空白序号行会作为一个明细区整体替换', () => {
  const rows = [
    { rowKey: 'word:0:0', cells: [{ value: '序号' }, { value: '物料名称' }] },
    { rowKey: 'word:0:1', cells: [{ value: '1' }, { value: '待填写' }] },
    { rowKey: 'word:0:2', cells: [{ value: '2' }, { value: '' }] },
    { rowKey: 'word:0:3', cells: [{ value: '3' }, { value: '空白位置' }] },
    { rowKey: 'word:0:4', cells: [{ value: '含税合计' }, { value: '' }] },
  ];
  assert.equal(C.reservedDetailRowCount(rows, 'word:0:1', 0), 3);
  rows[2].cells[1].value = '模板固定内容';
  assert.equal(C.reservedDetailRowCount(rows, 'word:0:1', 0), 1);
});

test('含税运总金额按整数分汇总并同步生成小写和人民币大写', () => {
  const total = C.sumAmountField([
    { _row: 3, 金额: '400.00' },
    { _row: 4, 金额: '800' },
    { _row: 5, 金额: '0.05' },
  ], '金额');
  assert.deepEqual(total, { cents: 120005n, lower: '1200.05', upper: '壹仟贰佰元零伍分' });
  assert.deepEqual(C.sumAmountField([{ _row: 3, 金额: '0' }], '金额'), { cents: 0n, lower: '0.00', upper: '零元整' });
  assert.throws(() => C.sumAmountField([{ _row: 8, 金额: '1.001' }], '金额'), /第 8 行金额须为非负数，且最多两位小数/);
  assert.throws(() => C.sumAmountField([{ _row: 9, 金额: '' }], '金额'), /第 9 行金额须为非负数/);
});

test('合同编号、交货地点和交货时间读取标签右侧内容', () => {
  const values = C.extractAdjacentLabelValues([
    ['合同编号：', 'HT-001', '', '交货地点', '杭州仓'],
    ['交货时间', '', '2026-10-01'],
    ['交货时间', '备注'],
  ], {
    contractNumber: ['合同编号', '合同号'],
    deliveryPlace: ['交货地点', '送货地址'],
    deliveryTime: ['交货时间', '交期'],
  }, [{ s: { r: 1, c: 0 }, e: { r: 1, c: 1 } }], [2]);
  assert.deepEqual(values, {
    contractNumber: 'HT-001',
    deliveryPlace: '杭州仓',
    deliveryTime: '2026-10-01',
  });
});

test('合同编号可从合并标签右侧读取', () => {
  const values = C.extractAdjacentLabelValues([
    ['                                     合同编号：', '', '', '', '', '', '', '', '', 'CGDD015036', ''],
    ['序号', '物料编码', '物料名称', '', '规格型号', 'SKU', '单位', '数量', '含税单价\n(元)', '含税总金额\n(元)', '备注'],
  ], {
    contractNumber: ['合同编号', '合同号'],
  }, [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 8 } },
    { s: { r: 0, c: 9 }, e: { r: 0, c: 10 } },
  ], [1]);
  assert.deepEqual(values, { contractNumber: 'CGDD015036' });
});

test('重复表头、空明细和超长明细均被拦截', () => {
  assert.throws(() => C.analyzeMatrix([['名称', '名称'], ['A', 'B']]), /重复字段/);
  assert.throws(() => C.analyzeMatrix([['名称']]), /只有表头/);
  assert.throws(() => C.analyzeMatrix([['名称'], ['A'], ['B']], 1), /超过 1 行/);
});

test('单值冲突必须明确策略，数字求和覆盖零值和小数', () => {
  const rows = [{ 金额: '0', 供应商: '甲' }, { 金额: '2.50', 供应商: '乙' }];
  assert.deepEqual(C.mappingIssues(rows, { p1: { field: '供应商', mode: 'single', strategy: '' } }, ''), ['供应商 有多个不同值，需要选择处理方式']);
  assert.equal(C.resolveField(rows, '金额', 'sum'), '2.5');
  assert.equal(C.resolveField(rows, '供应商', 'merge'), '甲、乙');
  assert.equal(C.resolveField(rows, '供应商', 'manual', '核实值'), '核实值');
});

test('非数字求和、空手工值和明细行缺失均被拦截', () => {
  const rows = [{ 金额: '1' }, { 金额: '异常' }];
  assert.throws(() => C.resolveField(rows, '金额', 'sum'), /非数字/);
  const issues = C.mappingIssues(rows, {
    a: { field: '金额', mode: 'single', strategy: 'sum' },
    b: { field: '金额', mode: 'single', strategy: 'manual', manual: '' },
    c: { field: '金额', mode: 'detail' },
  }, '');
  assert.ok(issues.some(item => item.includes('不能求和')));
  assert.ok(issues.some(item => item.includes('手工值不能为空')));
  assert.ok(issues.some(item => item.includes('尚未选择明细模板行')));
});

test('自定义合同文件名只过滤系统非法字符', () => {
  assert.equal(C.sanitizeFileName(' 杭州/采购:合同*2026 '), '杭州_采购_合同_2026');
  assert.equal(C.sanitizeFileName(''), '合同');
});

test('数量乘单价使用十进制定点运算并逐行四舍五入到分', () => {
  assert.equal(C.lineAmountCents('3','0.1'),30n);
  assert.equal(C.lineAmountCents('0','100'),0n);
  assert.equal(C.lineAmountCents('1','0.005'),1n);
  assert.equal(C.lineAmountCents('1','0.0049'),0n);
  assert.equal(C.lineAmountCents('1.25','10.50'),1313n);
  assert.equal(C.lineAmountCents('1,000','2.25'),225000n);
  for(const v of ['',null,'bad','-1','1,23','Infinity','0.000000001']) assert.throws(()=>C.lineAmountCents(v,'1'));
  assert.throws(()=>C.lineAmountCents('1',''));
  assert.throws(()=>C.lineAmountCents('999999999999999','999999999999999'));
});

test('五页预留明细模板保留乘积精度，合计与 Excel SUM 重算一致', () => {
  const sum = (...values) => C.formulaContractTotals(values.map((p, i) => ({ q: '1', p, _row: 8 + i })), { quantity: 'q', taxUnitPrice: 'p' });
  assert.deepEqual(sum('1.004', '1.004'), { amounts: [1.004, 1.004], raw: 2.008, cents: 201n, lower: '2.01', upper: '贰元零壹分' });
  assert.equal(sum('0.005', '0.005').lower, '0.01');
  assert.equal(sum('0.00499999', '0.00000001').lower, '0.01');
  assert.equal(sum('0').raw, 0);
  for (const p of ['', 'abc', '-2', '0.123456789']) assert.throws(() => sum(1, p), /第 9 行/);
  assert.throws(() => sum('999999999999999'), /超出/);
});

test('原表合计仅核对，兼容圆元与系统点零零写法', () => {
 const calculated={cents:8761200n,lower:'87612.00',upper:C.amountUpper(8761200n)};
 assert.deepEqual(C.compareSourceTotals({lower:'87,612.00',upper:'捌万柒仟陆佰壹拾贰点零零'},calculated),[]);
 assert.deepEqual(C.compareSourceTotals({},calculated),[]);
 assert.equal(C.compareSourceTotals({lower:'0',upper:'零元整'},calculated).length,2);
 assert.equal(C.compareSourceTotals({lower:'错误'},calculated).length,1);
 assert.equal(calculated.cents,8761200n);
});

test('无序号订单排除合计及创建审核页脚，保留四条物料', () => {
  const headers = ['物料编码', '物料名称', '数量', '单价'];
  const rows = [
    ['1201', '螺丝A', '2500', '0.017699'], ['1202', '螺丝B', '1000', '0.028319'],
    ['1203', '螺丝C', '1000', '0.033628'], ['1204', '螺丝D', '3000', '0.019469'],
    ['合计', '', '7500', ''], ['创建人', '测试人员', '', ''], ['创建日期', '2026/9/29', '', ''],
  ].map(values => Object.fromEntries(headers.map((header, i) => [header, values[i]])));
  assert.equal(C.selectDetailRows(rows, headers, { materialCode: '物料编码', materialName: '物料名称' }).length, 4);
});

test('交货日期只去除时间且不跨时区换日', () => {
  for (const [input, expected] of [
    ['2026/10/6 23:59:59', '2026/10/6'], ['2026-10-06T23:59:59Z', '2026-10-06'],
    ['2026年10月6日 23:59', '2026年10月6日'], ['2026-10-06', '2026-10-06'],
    ['', ''], ['另行约定', '另行约定'],
  ]) assert.equal(C.dateOnly(input), expected);
});

test('价税合计换算含税单价精确四舍五入到三位，不截断', () => {
  assert.deepEqual([[50,2500],[32,1000],[38,1000],[66,3000]].map(([a,q]) => C.taxPriceFromAmount(a,q)), ['0.02','0.032','0.038','0.022']);
  assert.equal(C.taxPriceFromAmount('1.00', '3'), '0.333');
  assert.equal(C.taxPriceFromAmount('1.00', '16'), '0.063');
  assert.equal(C.taxPriceFromAmount('1.00', '0.5'), '2');
  assert.equal(C.taxPriceFromAmount('0.00', '10'), '0');
  for (const q of ['', '0', '-1', '无']) assert.throws(() => C.taxPriceFromAmount('1.00', q));
  for (const a of ['', '-1', '无']) assert.throws(() => C.taxPriceFromAmount(a, '2'));
  const cents = C.lineAmountCents('3', C.taxPriceFromAmount('1.00', '3'));
  assert.equal(cents, 100n);
  const roundedTotal = C.sumAmountField([{amount: C.formatAmountCents(C.lineAmountCents('16', C.taxPriceFromAmount('1.00','16')))}], 'amount');
  assert.equal(C.compareSourceTotals({lower:'1.00'}, roundedTotal).length, 1);
});

test('合同式订单序号空白时，合计之后的银行和条款不进入明细', () => {
  const headers = ['序号','物料编码','物料名称','数量','备注'];
  const values = [
    ['', 'MAT01', '商品甲', '2500', '2026/10/6 00:00:00'],
    ['', 'MAT02', '商品乙', '1000', '2026/10/6 00:00:00'],
    ['含税合计（小写）：', '', '186.00', '', ''],
    ['交货地点','','乙方工厂','',''], ['', '', '开户行：', '', ''],
    ['合同条款','','这里是合同条款','',''],
  ];
  const rows = values.map((row,i) => Object.fromEntries([['_row',i+10], ...headers.map((key,j) => [key,row[j]])]));
  const result = C.selectDetailRows(rows, headers, {materialCode:'物料编码',materialName:'物料名称'});
  assert.deepEqual(result.map(row => row._row), [10,11]);
  assert.equal(C.dateOnly(result[0].备注),'2026/10/6');
});

test('CSV 解析保留引号内换行、逗号、转义引号与前导零', () => {
  const csv = '\uFEFF,,单据编号:,,CGDD990001,,,,,,"付款条件:\r\n",,,\r\n,001003010038,,"产品""A""",,,"¥806,019.47"';
  const matrix = C.parseCsvMatrix(csv);
  assert.equal(matrix.length, 2);
  assert.equal(matrix[0][2], '单据编号:');
  assert.equal(matrix[0][4], 'CGDD990001');
  assert.equal(matrix[0][10], '付款条件:\r\n');
  assert.equal(matrix[1][1], '001003010038');
  assert.equal(matrix[1][3], '产品"A"');
  assert.equal(matrix[1][6], '¥806,019.47');
});

test('同表连续多张采购订单按重复表头切分并平移合并单元格坐标', () => {
  const makeOrder = (code, date, qty, total) => [
    ['', '', '采购订单'],
    ['', '', '单据编号:', '', code, '', '', '价税合计:', '', total],
    ['', '物料编码', '', '物料名称', '', '规格型号', '单位', '', '数量', '交货日期', '单价', '金额', '价税合计', '备注'],
    ['', '1003010038', '', '虚构气床垫A', '', ' ', 'tao', '', qty, `${date} 23:59:59`, '113.274336', '100.00', total, ' '],
    ['', '合计', '', '', '', '', '', '', qty, '', '', '¥100.00', `¥${total}`, ''],
    ['', '创建人', '', '测试员甲', '', '', '', '审核人', '', '测试员乙'],
    ['', '创建日期', '', '2026/12/9', '', '', '', '审核日期', '', '2026/12/9'],
    [''],
  ];
  const matrix = [...makeOrder('CGDD990001', '2026/12/21', '10', '1280.00'), ...makeOrder('CGDD990002', '2027/1/15', '20', '2560.00')];
  const merges = [
    { s: { r: 1, c: 2 }, e: { r: 1, c: 3 } },
    { s: { r: 9, c: 2 }, e: { r: 9, c: 3 } },
  ];
  const sections = C.splitOrderSections(matrix, merges);
  assert.equal(sections.length, 2);
  assert.equal(sections[0].startRow, 0);
  assert.equal(sections[1].startRow, 7);
  assert.deepEqual(sections[1].merges, [{ s: { r: 2, c: 2 }, e: { r: 2, c: 3 } }]);

  const firstValues = C.extractAdjacentLabelValues(sections[0].matrix, { contractNumber: ['单据编号'], taxTotalLower: ['价税合计'] }, sections[0].merges, [2]);
  const secondValues = C.extractAdjacentLabelValues(sections[1].matrix, { contractNumber: ['单据编号'], taxTotalLower: ['价税合计'] }, sections[1].merges, [3]);
  assert.deepEqual(firstValues, { contractNumber: 'CGDD990001', taxTotalLower: '1280.00' });
  assert.deepEqual(secondValues, { contractNumber: 'CGDD990002', taxTotalLower: '2560.00' });

  const combined = C.combineSourceTotals([{ lower: firstValues.taxTotalLower }, { lower: secondValues.taxTotalLower }]);
  assert.deepEqual(combined, { lower: '3840.00', upper: '' });
});

test('单张订单和无合计续页重复表头均可安全切分且合并合计不吞异常', () => {
  const single = [
    ['物料编码', '物料名称', '数量', '单价'],
    ['M-1', '物料甲', '2', '10'],
  ];
  assert.equal(C.splitOrderSections(single).length, 1);

  const continued = [
    ['单据编号:', 'CGDD990003'],
    ['物料编码', '物料名称', '数量', '单价'],
    ['M-1', '物料甲', '2', '10'],
    ['物料编码', '物料名称', '数量', '单价'],
    ['M-2', '物料乙', '3', '20'],
  ];
  const sections = C.splitOrderSections(continued);
  assert.equal(sections.length, 2);
  assert.equal(sections[1].startRow, 3);
  const withNumber = [...continued.slice(0, 3), ['采购订单号：','CGDD990004'], ['采购主体：','甲公司'], ...continued.slice(3)];
  assert.equal(C.splitOrderSections(withNumber)[1].startRow, 3);

  assert.deepEqual(C.combineSourceTotals([{ lower: '¥910,802.00' }, { lower: '1,762,977.00' }]), { lower: '2673779.00', upper: '' });
  assert.deepEqual(C.combineSourceTotals([{ lower: '100.00', upper: '壹佰元整' }]), { lower: '100.00', upper: '壹佰元整' });
  assert.deepEqual(C.combineSourceTotals([{ lower: '100.00' }, { lower: '异常' }]), { lower: '100.00 + 异常', upper: '' });
});
