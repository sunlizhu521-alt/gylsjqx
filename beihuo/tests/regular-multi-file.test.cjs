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

function file(name, rows, sheet = '需求') {
  const book = X.utils.book_new();
  X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheet);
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

test('旧单文件缓存继续读取并恢复原填写，只有常规上传控件启用多选', async () => {
  const a = app(), records = fixtures([demand('旧需求.xlsx', [['运营甲', '0001', 7, 'OA-1', '主体甲']])]);
  delete records[3].files;
  await start(a, records);
  a.run('applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","原填写")');
  const restored = app(a.cache); await start(restored, records);
  assert.equal(restored.run('state.demandRows[0].quantityNumber'), 7);
  assert.equal(restored.run('state.demandRows[0].supplierRemarks'), '原填写');
  assert.match(a.run('renderSlot(slots.find(slot=>slot.id==="file-4"))'), /<input[^>]+\bmultiple\b/);
  for (const id of ['file-1', 'file-2', 'file-3', 'file-5', 'demand-b2b', 'demand-electronic', 'demand-parts']) {
    a.context.slotId = id;
    assert.doesNotMatch(a.run('renderSlot(slots.find(slot=>slot.id===slotId))'), /<input[^>]+\bmultiple\b/);
  }
});

test('常规多文件整组替换及IndexedDB刷新恢复，取消选择不清空，其他类别保留单文件', async () => {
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
