const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const X = require('../../vendor/xlsx.full.min.js');

function storage() {
  const values = {};
  Object.defineProperties(values, {
    getItem: { value: key => values[key] ?? null },
    setItem: { value: (key, value) => { values[key] = value; } },
    removeItem: { value: key => { delete values[key]; } },
  });
  return values;
}

function app(cache = storage(), db = new Map()) {
  const elements = new Map(), alerts = [], warnings = [];
  const document = { addEventListener() {}, querySelector(selector) {
    if (!elements.has(selector)) elements.set(selector, {
      events: {}, value: '', innerHTML: '', textContent: '',
      addEventListener(event, handler) { this.events[event] = handler; },
      querySelectorAll() { return []; }, setAttribute() {},
    });
    return elements.get(selector);
  } };
  const context = vm.createContext({ document, console: { ...console, warn: (...args) => warnings.push(args) },
    window: { XLSX: X, JSZip: {}, localStorage: cache, alert: text => alerts.push(text), confirm: () => true },
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../file-library.js'), 'utf8').replace(/\ninit\(\)\.catch\([\s\S]*$/, ''), context);
  const run = code => vm.runInContext(code, context);
  context.openDb = async () => ({ close() {} });
  context.getRecord = async (_, id) => db.get(id);
  context.putRecord = async (_, record) => { db.set(record.id, record); };
  context.deleteRecord = async (_, id) => { db.delete(id); };
  run('renderShell=()=>{};renderDemandDashboard=()=>{state.filteredRows=getFilteredDemandRows();updateDemandMetrics()};state.dirty=false');
  return { context, run, elements, cache, db, alerts, warnings };
}

function file(name, rows, sheet = '需求', extraSheets = {}) {
  const book = X.utils.book_new();
  X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheet);
  for (const [tab, data] of Object.entries(extraSheets)) X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(data), tab);
  const bytes = X.write(book, { type: 'buffer', bookType: 'xlsx' });
  return { name, size: bytes.length, arrayBuffer: async () => bytes };
}
function record(id, f, extra = {}) { return { id, file: f, name: f.name, size: f.size, applied: true, uploadId: id + '-1', ...extra }; }
const demandHeaders = ['申请人', '物料编码', '数量', '流程号', '采购主体'];
function demand(name, rows) { return file(name, [demandHeaders, ...rows]); }
function fixtures(files, category = 'regular') {
  const id = { regular: 'file-4', b2b: 'demand-b2b', electronic: 'demand-electronic', parts: 'demand-parts' }[category];
  return [
    record('file-1', file('商品.xlsx', [['物料编码', '', 'SKU', '物料名称'], ['0001', '', 'SKU-01', '商品甲'], ['0002', '', 'SKU-02', '商品乙']], '商品')),
    record('file-2', file('分工.xlsx', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量'], ['0001', '0001', '采购甲', '供应商甲', 1], ['0002', '0002', '采购乙', '供应商乙', 1]], '产品线明细')),
    record('file-3', file('花名册.xlsx', [['姓名', '一级部门'], ['运营甲', '事业部甲'], ['运营乙', '事业部乙']], '花名册')),
    record(id, files[0], { files }),
  ];
}
async function start(a, records, category = 'regular') {
  a.context.records = records; a.context.category = category;
  a.run('state.activeCategory=category;state.records=new Map(records.map(record=>[record.id,record]));state.dirty=true');
  await a.run('refreshDemandDashboard({preserveEdits:true})');
}
const plain = value => JSON.parse(JSON.stringify(value));
const quantities = a => a.run('demandQuantitySummary(state.demandRows,state.filteredRows)');

test('四类备货在分组和筛选前将 DME BU 归到全球招商事业部，保留其他部门和数量', async () => {
  for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
    const a = app(), records = fixtures([file('需求.xlsx', [
      [...demandHeaders, '事业部'],
      ['运营甲', '0001', 2, 'OA-1', '', '源表部门'],
      ['运营乙', '0001', 3, 'OA-1'],
      ['运营丙', '0001', 4, 'OA-1', '', 'DME BU'],
      ['无花名册', '0001', 1, 'OA-1', '', 'DME BU'],
    ])], category);
    records[2] = record('file-3', file('花名册.xlsx', [
      ['姓名', '一级部门'], ['运营甲', ' dme　bu '], ['运营乙', '全球招商事业部'], ['运营丙', '国内事业部'],
    ]));
    await start(a, records, category);
    const editable = ['b2b', 'electronic'].includes(category);
    const global = '全球招商事业部';
    assert.deepEqual(plain(a.run('state.demandRows.map(r=>[r.businessUnit,r.quantityNumber])')), editable
      ? [[global,2],[global,3],['国内事业部',4],[global,1]] : [[global,6],['国内事业部',4]], category);
    a.run('state.filters.get("businessUnit").add("全球招商事业部")');
    assert.equal(a.run('getFilteredDemandRows().reduce((n,r)=>n+r.quantityNumber,0)'),6);
    assert.equal(quantities(a).total.allocated,10);
    if (editable) {
      a.run('applyB2bEdit(state.demandRows[0].rowId,"businessUnit","DME BU")');
      assert.equal(a.run('state.demandRows[0].businessUnit'),global);
      a.run('applyB2bEdit(state.demandRows[1].rowId,"businessUnit","");applyB2bBulk({businessUnit:"DME BU"})');
      assert.equal(a.run('state.demandRows[1].businessUnit'),global);
      assert.equal(a.run('state.demandRows[2].businessUnit'),'国内事业部');
    }
    const { workbook } = a.run('buildDetailWorkbook(state.demandRows,true)');
    for (const name of workbook.SheetNames) {
      const [head,...rows] = X.utils.sheet_to_json(workbook.Sheets[name],{ header:1 });
      assert.deepEqual(rows.map(row=>row[head.indexOf('事业部')]).sort(),editable
        ? [global,global,global,'国内事业部'].sort() : [global,'国内事业部'].sort());
    }
  }
});

test('常规备货全部文件参与分配，同OA按原规则合计，不同OA/事业部及零值保留，下载与预览一致', async () => {
  const a = app(), records = fixtures([
    demand('第一批.xlsx', [['运营甲', '0001', 2, 'OA-1', '主体甲'], ['运营甲', '0001', 3, 'OA-2', '主体甲']]),
    demand('第二批.xlsx', [['运营甲', '0001', 4.125, 'OA-1', '主体甲'], ['运营乙', '0001', 0, 'OA-1', '主体乙'], ['运营甲', '0002', 5, 'OA-3', '主体甲']]),
  ]);
  await start(a, records);
  assert.deepEqual(plain(a.run('state.demandRows.map(row=>[row.oaProcessNo,row.businessUnit,row.quantityNumber])')), [
    ['OA-1', '事业部甲', 6.125], ['OA-2', '事业部甲', 3], ['OA-1', '事业部乙', 0], ['OA-3', '事业部甲', 5],
  ]);
  assert.deepEqual(plain(a.run('state.demandRows[0].sourceRows.map(row=>row.sourceFile)')), ['第一批.xlsx', '第二批.xlsx']);
  assert.deepEqual(plain(quantities(a).files.map(f=>[f.sourceCount,f.count,f.original,f.allocated,f.problems])),
    [[2,2,5,5,0], [3,3,9.125,9.125,0]]);
  assert.match(a.elements.get('#demandQuantityCheck').innerHTML, /合并后共 4 行明细/);
  a.run('state.filters.get("buyer").add("采购甲");renderDemandDashboard()');
  assert.deepEqual(plain(quantities(a).files.map(f=>f.filtered)),[5,4.125]);
  assert.equal(quantities(a).total.allocated,14.125);
  for (const combined of [false, true]) {
    a.context.combined = combined;
    const { workbook } = a.run('buildDetailWorkbook(state.demandRows,combined)');
    const out = X.read(X.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
    const names = combined ? ['汇总'] : out.SheetNames;
    const rows = names.flatMap(name => X.utils.sheet_to_json(out.Sheets[name], { header: 1 }).slice(1));
    assert.equal(rows.length, 4);
    const headers = X.utils.sheet_to_json(out.Sheets[names[0]], { header: 1 })[0];
    const qty = headers.indexOf('数量'), code = headers.indexOf('正确物料编码');
    assert.equal(rows.reduce((sum, row) => sum + row[qty], 0), 14.125);
    assert(rows.every(row => ['0001', '0002'].includes(row[code])));
    const quantityCell = out.Sheets[names[0]][X.utils.encode_cell({ r: 1, c: qty })];
    assert.equal(quantityCell.t, 'n'); assert.equal(quantityCell.z, '0');
  }
});

test('常规同名文件跨文件合并，漏行、重复或合并数量异常都提示原行', async () => {
  const a = app();
  await start(a, fixtures([2,3].map(q=>demand('同名.xlsx', [['运营甲','0001',q,'OA-1']]))));
  assert.deepEqual(plain(quantities(a).files.map(f=>[f.original,f.allocated,f.filtered])),[[2,2,2],[3,3,3]]);
  a.run('state.demandRows[0].quantityNumber=4');
  assert.equal(quantities(a).total.problems,2);
  assert(Number.isNaN(quantities(a).total.allocated));
  a.run('state.demandRows[0].quantityNumber=5;state.demandRows.push(state.demandRows[0])');
  assert.match(quantities(a).issues[0],/同名.xlsx.*第 2 行.*重复分配/);
  a.run('state.demandRows.length=0');
  assert.equal(quantities(a).total.allocated,0);
  assert.match(quantities(a).issues[1],/2\. 同名.xlsx.*第 2 行.*未进入分配明细/);
});

test('配件需求按原行核对跨OA合并数量，保留零值，筛选只影响下载范围', async () => {
  const a = app();
  await start(a, fixtures([demand('配件.xlsx', [
    ['运营甲','0001',2,'OA-1'], ['运营甲','0001',3,'OA-2'], ['运营甲','0002',0,'OA-3']
  ])], 'parts'), 'parts');
  assert.equal(a.elements.get('#demandQuantityCheck').hidden,false);
  assert.equal(a.run('state.demandRows.length'),2);
  a.run('state.filters.get("buyer").add("采购乙");renderDemandDashboard()');
  assert.deepEqual(plain(quantities(a).total), {name:'合计',original:5,allocated:5,filtered:0,sourceCount:3,count:3,blank:0,slash:0,problems:0});
});

test('常规和配件核对读取底层数量，不重复计算合计标签和汇总公式，不漏只有数量的明细', async () => {
  for (const category of ['regular','parts']) {
    const a=app();
    const f=file('需求.xlsx', [['物料编码','数量'],['0001',{t:'n',v:2.25,z:'0'}],['',3],
      ['合计',5.25],['',{t:'n',v:5.25,f:'SUM(B2:B3)'}]]);
    await start(a,fixtures([f],category),category);
    const { total }=quantities(a);
    assert.deepEqual([total.sourceCount,total.original,total.allocated,total.problems],[2,5.25,5.25,0]);
    assert.deepEqual(plain(a.run('state.demandRows.map(r=>r.quantityNumber)')),[2.25,3]);
  }
});

test('2B无数量列的配件资料仅说明，含数量但未识别的工作表仍需核对', async () => {
  const a=app(), f=file('订单.xlsx',[['SKU','数量'],['SKU1',3]],'订单',{
    配件说明:[['SPARE PART SKU','配件名称'],['S1','附件']],
    漏填编码:[['序号','数量'],[1,20]],
  });
  await start(a,fixtures([f],'b2b'),'b2b');
  const {total,notes,issues}=quantities(a);
  assert.equal(total.problems,1);
  assert.equal(total.original,3);
  assert.match(notes[0],/配件说明.*没有数量列/);
  assert.match(issues[0],/漏填编码.*未识别/);
});

test('2B上传、修改和恢复后按原数量核对，等额增减不抵消行差异', async () => {
  const a=app(), records=fixtures([file('订单.xlsx', [['物料编码','数量'],['0001',2],['0002',8],['合计',10]])],'b2b');
  await start(a,records,'b2b');
  assert.equal(a.elements.get('#demandQuantityCheck').hidden,false);
  assert.equal(quantities(a).total.original,10);
  a.run('applyB2bEdit(state.demandRows[0].rowId,"quantity","4");applyB2bEdit(state.demandRows[1].rowId,"quantity","6")');
  const restored = app(a.cache);
  await start(restored,records,'b2b');
  for (const view of [a,restored]) {
    view.run('state.filters.get("buyer").add("采购乙");renderDemandDashboard()');
    const check=quantities(view);
    assert.equal(check.total.problems,2);
    assert.equal(check.total.filtered,6);
    assert.equal(check.total.allocated,10);
    assert.match(check.issues[0],/订单.xlsx.*第 2 行.*原表数量 2.*分配数量 4/);
  }
});

test('常规、2B和配件保留空白、斜杠及异常明细，列出数量问题，不以零替代', async () => {
  for (const category of ['regular','b2b','parts']) {
    const a=app();
    await start(a, fixtures([file('异常.xlsx', [['物料编码','数量'],['0001',''],['0002','/'],['0003','不明']])], category), category);
    const check=quantities(a);
    assert.deepEqual([check.total.sourceCount,check.total.count,check.total.blank,check.total.slash,check.total.problems],[3,3,1,1,3]);
    assert(Number.isNaN(check.total.original));
    assert(Number.isNaN(check.total.allocated));
    assert.match(check.issues[1],/异常.xlsx.*第 3 行/);
  }
});

test('同名文件同sheet同行有独立来源ID，手填备注和交期缓存恢复不串行', async () => {
  const a = app(), records = fixtures([
    demand('同名.xlsx', [['运营甲', '0001', 1, 'OA-1', '主体甲']]),
    demand('同名.xlsx', [['运营甲', '0001', 2, 'OA-2', '主体甲']]),
  ]);
  await start(a, records);
  const ids = a.run('state.demandRows.map(getSupplierRowId)');
  assert.equal(new Set(ids).size, 2);
  a.run('applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","第一份备注");applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierRemarks","第二份备注");applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierDeliveryDate","2026-12-20")');
  const restored = app(a.cache); await start(restored, records);
  assert.deepEqual(plain(restored.run('state.demandRows.map(row=>[row.supplierRemarks,row.supplierDeliveryDate])')), [['第一份备注', ''], ['第二份备注', '2026-12-20']]);
  await restored.run('refreshDemandDashboard({preserveEdits:true})');
  assert.deepEqual(plain(restored.run('state.demandRows.map(row=>row.quantityNumber)')), [1, 2]);
});

test('不同货好时间跨文件拆行，分别手填交期备注后刷新不串行', async () => {
  const a = app(), header = [...demandHeaders, '要求货好时间'];
  const records = fixtures([
    file('第一批.xlsx', [header, ['运营甲', '0001', 2, 'OA-1', '主体甲', '2026-12-01'], ['运营甲', '0001', 7, 'OA-1', '主体甲', '2026-12-08']]),
    file('第二批.xlsx', [header, ['运营甲', '0001', 3, 'OA-1', '主体甲', '2026年12月1日']]),
  ]);
  await start(a, records);
  assert.deepEqual(plain(a.run('state.demandRows.map(r=>[r.requiredReadyDate,r.quantityNumber])')), [['2026-12-01',5],['2026-12-08',7]]);
  a.run('applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","第一批备注");applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierRemarks","第二批备注");applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierDeliveryDate","2026-12-09")');
  const restored = app(a.cache); await start(restored, records);
  assert.deepEqual(plain(restored.run('state.demandRows.map(r=>[r.requiredReadyDate,r.quantityNumber,r.supplierRemarks,r.supplierDeliveryDate])')), [['2026-12-01',5,'第一批备注',''],['2026-12-08',7,'第二批备注','2026-12-09']]);
});

test('旧单文件缓存继续恢复原填写，仅常规和电控需求支持多选', async () => {
  const a = app(), records = fixtures([demand('旧需求.xlsx', [['运营甲', '0001', 7, 'OA-1', '主体甲']])]);
  delete records[3].files;
  await start(a, records);
  a.run('applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","原填写")');
  const restored = app(a.cache); await start(restored, records);
  assert.equal(restored.run('state.demandRows[0].quantityNumber'), 7);
  assert.equal(restored.run('state.demandRows[0].supplierRemarks'), '原填写');
  assert.match(a.run('renderSlot(slots.find(slot=>slot.id==="file-4"))'), /<input[^>]+\bmultiple\b/);
  assert.match(a.run('renderSlot(slots.find(slot=>slot.id==="demand-electronic"))'), /<input[^>]+\bmultiple\b/);
  for (const id of ['file-1', 'file-2', 'file-3', 'file-5', 'sales-channels', 'demand-b2b', 'demand-parts']) {
    a.context.slotId = id;
    assert.doesNotMatch(a.run('renderSlot(slots.find(slot=>slot.id===slotId))'), /<input[^>]+\bmultiple\b/);
  }
});

test('常规多文件整组替换及IndexedDB刷新恢复，取消选择不清空，2B保留单文件', async () => {
  const a = app(), records = fixtures([demand('原需求.xlsx', [['运营甲', '0001', 10, 'OA-old', '主体甲']])]);
  records.forEach(record => a.db.set(record.id, record));
  await start(a, records);
  a.context.files = [demand('甲.xlsx', [['运营甲', '0001', 1, 'OA-new1', '主体甲']]), demand('乙.xlsx', [['运营甲', '0001', 2, 'OA-new2', '主体甲']])];
  await a.run('savePendingFile("file-4",files)');
  assert.equal(a.db.get('file-4').files.length, 2);
  assert.deepEqual(plain(a.run('state.demandRows.map(row=>row.oaProcessNo)')), ['OA-new1', 'OA-new2']);
  const restored = app(a.cache, a.db); await restored.run('refresh()');
  assert.deepEqual(plain(restored.run('state.demandRows.map(row=>row.quantityNumber)')), [1, 2]);
  await restored.run('savePendingFile("file-4",[])');
  assert.equal(restored.run('state.demandRows.length'), 2);
  a.context.replacement = [demand('替换.xlsx', [['运营甲', '0001', 0, 'OA-latest', '主体甲']])];
  await a.run('savePendingFile("file-4",replacement)');
  assert.equal(a.db.get('file-4').files.length, 1);
  assert.deepEqual(plain(a.run('state.demandRows.map(row=>[row.oaProcessNo,row.quantityNumber])')), [['OA-latest', 0]]);
  await a.run('savePendingFile("demand-b2b",files)');
  assert.equal(a.db.get('demand-b2b').name, '甲.xlsx');
  assert.equal(a.db.get('demand-b2b').files?.length || 1, 1);
});

test('电控多选逐文件读取BOM和普通表，分别取文件名备货号，同行手填和批量更新刷新后独立保留', async () => {
  const a = app(), id = 'demand-electronic';
  const oa1 = 'MDST-DZZPPJ20261217084', oa2 = 'MDST-DZZPPJ20261217085';
  const bom = file('AX10手控器备货物料-' + oa1 + '.xlsx', [
    ['序号', '', '物料名称', '规格型号', '需求数量', '单位'], [1, '0001', '手控器', '黑', 2, '个'],
    [2, '0002', '无需求', '', '/', '个'],
  ]);
  const other = file('E61备货物料' + oa2 + ' (1).xlsx', [
    ['数量', '物料编码', '采购主体', '事业部', '申请人', '0A备货号'],
    [0, '0001'], [4, '0002', '指定主体', '指定部门', '指定人员', '表内编号'],
  ]);
  const records = fixtures([bom], 'electronic');
  records.slice(0, 3).forEach(r => a.db.set(r.id, r));
  a.run('state.activeCategory="electronic";bindEvents()');
  const input = { dataset: { upload: id }, files: [bom, other, bom], value: 'selected' };
  await a.elements.get('#demandSlot').events.change({ target: { closest: () => input } });
  assert.equal(a.db.get(id).files.length, 3);
  assert.equal(a.run('state.filenameShortName'), 'AX10&E61');
  assert.equal(a.elements.get('#filenameShortNameInput').value, 'AX10&E61');
  assert.equal(a.run('state.demandRows.quantitySources.size'), 3);
  assert.equal(a.run('state.skippedRows.length'), 2);
  assert.equal(a.run('new Set(state.demandRows.map(r=>r.rowId)).size'), 4);
  const defaults = ['电控生产部', '许椿榆', '浙江迈德斯特医疗器械科技有限公司'];
  assert.deepEqual(plain(a.run('state.demandRows.map(r=>[r.quantityNumber,r.oaProcessNo,r.businessUnit,r.applicant,r.purchaseEntity])')), [
    [2, oa1, ...defaults], [0, oa2, ...defaults], [4, '表内编号', '指定部门', '指定人员', '指定主体'], [2, oa1, ...defaults],
  ]);
  a.run('applyB2bEdit(state.demandRows[0].rowId,"purchaseOrderNo","001");applyB2bEdit(state.demandRows[3].rowId,"purchaseOrderNo","002")');
  a.run('applyB2bEdit(state.demandRows[1].rowId,"applicant","手填");applyB2bBulk({applicant:"批量",oaProcessNo:"兜底号"})');
  const restored = app(a.cache, a.db);
  restored.run('state.activeCategory="electronic"');
  await restored.run('refresh()');
  assert.equal(restored.run('currentAllocationName()'), 'AX10&E61');
  restored.run('applyB2bBulk({applicant:"批量更新"})');
  assert.deepEqual(plain(restored.run('state.demandRows.map(r=>[r.applicant,r.oaProcessNo,r.purchaseOrderNo])')), [
    ['批量更新', oa1, '001'], ['手填', oa2, ''], ['指定人员', '表内编号', ''], ['批量更新', oa1, '002'],
  ]);
  const { workbook } = restored.run('buildDetailWorkbook(state.filteredRows,true,ELECTRONIC_COLUMNS)');
  const sheet = X.read(X.write(workbook, { type:'buffer',bookType:'xlsx' }), {cellNF:true}).Sheets['汇总'];
  const preview = plain(restored.run('state.filteredRows.map(r=>[r.oaProcessNo,r.purchaseOrderNo,r.quantityNumber])'));
  assert.deepEqual([2,3,4,5].map(r=>[sheet['M'+r].v,sheet['Q'+r].v,sheet['K'+r].v]), preview);
  for (const r of [2,3,4,5]) assert.equal(sheet['C'+r].v, sheet['M'+r].v === '表内编号' ? '指定部门' : '电控生产部');
  assert.equal(sheet.K3.z,'0');
});

test('电控旧缓存自动补齐多个简称，手动简称保留，其他类别不变', async () => {
  const a = app(), files = ['AX10-MDST-DZZPPJ20261217084.xlsx', 'E61电控.xlsx', 'AX10备货.xlsx', 'Z57-PJ备件.xlsx']
    .map(name => file(name, [['物料编码', '数量'], ['0001', 2]]));
  const records = fixtures(files, 'electronic');
  const key = 'gylsjqx-beihuo-draft-v1:electronic:' + records[3].uploadId;
  a.cache.setItem(key, JSON.stringify({version:1, edits:[], filenameShortName:'AX10-MDST-DZZPPJ20261217084'}));
  await start(a, records, 'electronic');
  assert.equal(a.run('state.filenameShortName'), 'AX10&E61&Z57-PJ');
  a.run('bindEvents()');
  const input = a.elements.get('#filenameShortNameInput');
  input.value = '本周电控'; input.events.input();
  const restored = app(a.cache);
  await start(restored, records, 'electronic');
  assert.equal(restored.run('currentAllocationName()'), '本周电控');
  restored.run('state.filenameShortName=""');
  assert.equal(restored.run('currentAllocationName()'), 'AX10&E61&Z57-PJ');
  const regular = app();
  await start(regular, fixtures(files.slice(1)));
  assert.equal(regular.run('state.filenameShortName'), 'E61');
  assert.equal(regular.elements.get('#demandQuantityCheck').hidden, false);
});

test('电控按文件和整批核对，原表空白和斜杠单列，筛选不影响总数，等额增减仍逐行提示', async () => {
  const a = app(), header = ['物料编码', '需求数量'];
  const records = fixtures([
    file('AX10.xlsx', [header, ['0001', 3], ['0001', 0], ['0002', '/'], ['0002', ''], ['合计',3]]),
    file('E61.xlsx', [header, ['0002', 4.125], ['0001', 2]]),
  ], 'electronic');
  await start(a, records, 'electronic');
  const summary = () => quantities(a);
  assert.deepEqual(plain(summary().total), {name:'合计',original:9.125,allocated:9.125,filtered:9.125,sourceCount:4,count:4,blank:1,slash:1,problems:0});
  a.run('state.filters.get("buyer").add("采购乙");renderDemandDashboard()');
  assert.equal(summary().total.filtered,4.125);
  assert.equal(summary().total.allocated,9.125);
  assert.equal(summary().issues.length,0);
  a.run('applyB2bEdit(state.demandRows[0].rowId,"quantity","1");applyB2bEdit(state.demandRows[3].rowId,"quantity","4")');
  const check = summary();
  assert.equal(check.total.original, check.total.allocated);
  assert.deepEqual(plain(check.files.map(r=>r.allocated-r.original)),[-2,2]);
  assert.equal(check.issues.length,2);
  assert.match(check.issues[0],/AX10.xlsx.*第 2 行.*原表数量 3.*分配数量 1/);
  assert.match(a.elements.get('#demandQuantityCheck').innerHTML,/待核对 2 项/);
  a.run('state.demandRows.splice(1,1)');
  assert.match(summary().issues.join(' '),/第 3 行.*未进入分配明细/);
});

test('电控原表数量异常、重复来源行不会误报一致，修正明细后仍可看到原始异常', async () => {
  const a = app();
  await start(a, fixtures([file('A1.xlsx', [['物料编码','数量'],['0001','异常'],['0002',5]])], 'electronic'), 'electronic');
  const check = () => quantities(a);
  assert(Number.isNaN(check().total.original));
  assert(Number.isNaN(check().total.allocated));
  a.run('applyB2bEdit(state.demandRows[0].rowId,"quantity","0")');
  assert.equal(check().total.allocated,5);
  assert.match(check().issues[0],/原表需求数量异常/);
  a.run('state.demandRows.push(state.demandRows[1])');
  assert.match(check().issues.join(' '),/重复分配/);
});

test('电控文件名有多个备货号或编号不完整时不猜测，旧单文件可继续填写和清空默认值', async () => {
  const a = app();
  const oa = 'MDST-DZZPPJ20261217084';
  const files = [oa + '-MDST-DZZPPJ20261215083', oa + '0', oa.slice(0, -1), 'MDST-DGFK20261217084']
    .map(name => file(name + '.xlsx', [['物料编码', '数量'], ['0001', 1]]));
  await start(a, fixtures(files,'electronic'),'electronic');
  assert.deepEqual(plain(a.run('state.demandRows.map(r=>r.oaProcessNo)')), ['','','','']);
  assert.match(a.run('state.importNotes.join("")'), /多个备货号/);
  const records = fixtures([file(oa + '.xlsx', [['物料编码', '数量'], ['0001', 1]])],'electronic');
  delete records[3].files;
  const legacy = app();
  await start(legacy, records,'electronic');
  assert.equal(legacy.run('state.demandRows[0].oaProcessNo'), oa);
  legacy.run('applyB2bEdit(state.demandRows[0].rowId,"applicant","")');
  const restored = app(legacy.cache);
  await start(restored, records,'electronic');
  assert.equal(restored.run('state.demandRows[0].applicant'),'');
});

test('电控拖放逐文件检查表头，禁止遗漏无效文件后继续导出，重新选择整组替换', async () => {
  const a = app(), id = 'demand-electronic';
  const good = file('有效.xlsx', [['SKU', '需求数量'], ['SKU-01', 3]]);
  fixtures([good], 'electronic').slice(0,3).forEach(r => a.db.set(r.id, r));
  a.run('state.activeCategory="electronic";bindEvents()');
  const card = { dataset:{drop:id}, classList:{remove(){}} };
  const drop = files => a.elements.get('#demandSlot').events.drop({target:{closest:()=>card},preventDefault(){},dataTransfer:{files}});
  await drop([good, file('缺数量.xlsx', [['物料编码','单价'],['0001',3]])]);
  assert.equal(a.run('state.filteredRows.length'),0);
  assert.match(a.elements.get('#libraryState').textContent,/缺数量\.xlsx.*数量/);
  await drop([good, good]);
  assert.equal(a.run('state.demandRows.length'),2);
  a.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","旧备注")');
  await drop([good]);
  assert.equal(a.run('state.demandRows.length'),1);
  assert.equal(a.run('state.demandRows[0].supplierRemarks'),'');
  assert.equal(a.run('state.demandRows[0].oaProcessNo'),'');
});

test('选择与拖放均传入全部常规文件，读取失败不导出旧结果或半份数据，恢复上传可继续', async () => {
  const a = app(), records = fixtures([demand('原需求.xlsx', [['运营甲', '0001', 10, 'OA-old', '主体甲']])]);
  records.forEach(record => a.db.set(record.id, record)); await start(a, records); a.run('bindEvents()');
  const files = [demand('甲.xlsx', [['运营甲', '0001', 1, 'OA-new1', '主体甲']]), demand('乙.xlsx', [['运营甲', '0001', 2, 'OA-new2', '主体甲']])];
  const input = { dataset: { upload: 'file-4' }, files, value: 'selected' };
  await a.elements.get('#demandSlot').events.change({ target: { closest: () => input } });
  assert.equal(a.run('state.demandRows.length'), 2); assert.equal(input.value, '');
  const card = { dataset: { drop: 'file-4' }, classList: { remove() {} } };
  await a.elements.get('#demandSlot').events.drop({ target: { closest: () => card }, preventDefault() {}, dataTransfer: { files: [files[0], { name: '无法读取.xlsx', size: 1, arrayBuffer: async () => { throw new Error('读取失败'); } }] } });
  assert.equal(a.run('state.demandRows.length'), 0); assert.equal(a.run('state.filteredRows.length'), 0);
  assert.equal(a.elements.get('#demandQuantityCheck').hidden,true);
  assert.equal(a.elements.get('#demandQuantityCheck').innerHTML,'');
  let writes = 0; a.context.writeStyledDetailWorkbook = async () => { writes++; };
  await a.run('downloadDetailWorkbook(true)'); assert.equal(writes, 0);
  input.files = files;
  await a.elements.get('#demandSlot').events.change({ target: { closest: () => input } });
  assert.equal(a.run('state.demandRows.length'), 2);
  await a.run('downloadDetailWorkbook(true)'); assert.equal(writes, 1);
});

test('多文件中无物料表头明确提示来源并清空结果，无效扩展名不覆盖原文件组', async () => {
  const a = app(), records = fixtures([demand('可用.xlsx', [['运营甲', '0001', 3, 'OA-1', '主体甲']])]);
  records.forEach(record => a.db.set(record.id, record)); await start(a, records);
  const original = a.db.get('file-4');
  a.context.invalidFiles = [records[3].file, { name: '误选.pdf', size: 100 }];
  await a.run('savePendingFile("file-4",invalidFiles)');
  assert.equal(a.db.get('file-4'), original); assert.equal(a.run('state.demandRows.length'), 1);
  assert.match(a.alerts[0], /误选\.pdf/);
  a.context.noHeaders = [records[3].file, file('错误表头.xlsx', [['供应商', '金额'], ['供应商甲', 5]])];
  await a.run('savePendingFile("file-4",noHeaders)');
  assert.equal(a.run('state.demandRows.length'), 0);
  assert.equal(a.run('state.filteredRows.length'), 0);
  assert.match(a.elements.get('#libraryState').textContent, /错误表头\.xlsx.*物料编码表头/);
});

test('跨文件同组含空白或异常数量时不把部分合计当完整数量，空OA仍逐行保留', async () => {
  const a = app(), records = fixtures([
    demand('完整数量.xlsx', [['运营甲', '0001', 3, 'OA-1', '主体甲'], ['运营甲', '0002', 2, '', '主体甲']]),
    demand('待核对数量.xlsx', [['运营甲', '0001', '', 'OA-1', '主体甲'], ['运营甲', '0002', 4, '', '主体甲'], ['运营甲', '0002', '不明', 'OA-2', '主体甲']]),
  ]);
  await start(a, records);
  const rows = a.run('state.demandRows');
  assert.equal(rows.length, 4);
  assert(Number.isNaN(rows[0].quantityNumber)); assert.equal(rows[0].quantity, '');
  assert.equal(rows[1].quantityNumber, 2); assert.equal(rows[2].quantityNumber, 4);
  assert(Number.isNaN(rows[3].quantityNumber));
  assert.equal(rows[0].sourceRows.length, 2);
});
