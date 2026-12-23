const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const XLSX = require('../../vendor/xlsx.full.min.js');

function loadApp() {
  const elements = new Map();
  const context = vm.createContext({
    console,
    document: { querySelector(selector) {
      if (!elements.has(selector)) elements.set(selector, {});
      return elements.get(selector);
    } },
    window: { XLSX: { ...XLSX } },
  });
  const source = fs.readFileSync(path.join(__dirname, '../file-library.js'), 'utf8');
  vm.runInContext(source.replace(/\ninit\(\)\.catch\([\s\S]*$/, ''), context);
  vm.runInContext('state.activeCategory = "b2b"; state.dirty = false; renderDemandDashboard = () => {}', context);
  return { context, elements, run: code => vm.runInContext(code, context) };
}

function record(sheets, name = '合成需求.xlsx', id = 'demand-b2b') {
  const book = XLSX.utils.book_new();
  for (const [sheetName, rows] of Object.entries(sheets)) {
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet(rows), sheetName);
  }
  const bytes = XLSX.write(book, { type: 'buffer', bookType: 'xlsx' });
  return { id, name, file: { name, arrayBuffer: async () => bytes } };
}

const SAMPLE_HEADER = ['MODEL', 'SKU', '产品名称', '物料编码', '下单sku', '数量', '采购 反馈', '对接采购', '采购反馈'];
function fixture(demandRows = [
  SAMPLE_HEADER,
  ['M1', 'SOURCE-1', '源名称一', '0001', 'ORDER-1', 2, '备用配件', '徐英', '未交付足够'],
  ['M1', 'SOURCE-1', '源名称一', '0001', 'ORDER-1', 3, '', '徐英', '第二批'],
  ['M3', 'SOURCE-3', '源名称三', '0003', 'ORDER-3', 0, '', '操思敏', ''],
]) {
  return {
    category: record({ 商品: [
      ['物料编码', '', 'SKU', '物料名称', '销售系列', '采购组'],
      ['0101', '', 'DIM-1', '维度名称一', '系列一', '组一'],
      ['0202', '', 'DIM-2', '维度名称二', '系列二', '组二'],
      ['0303', '', '', '', '系列三', '组三'],
    ] }, '商品.xlsx', 'file-1'),
    purchaseDivision: record({ 产品线明细: [
      ['采购组', '备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量', '生产周期'],
      ['组一', '0001', '0101', '李奇', '供应商甲', 5, '20天'],
      ['组二', '0002', '0202', '邢芳芳', '供应商乙', 2, '30天'],
      ['组三', '0003', '0303', '', '供应商丙', 0, ''],
    ] }, '分工.xlsx', 'file-2'),
    roster: record({ 花名册: [['姓名', '一级部门'], ['申请甲', '海外事业一部'], ['申请乙', '国内事业部']] }, '花名册.xlsx', 'file-3'),
    demand: record({ Sheet1: demandRows }),
    singapore: null,
  };
}

async function prepared(records = fixture()) {
  const app = loadApp();
  app.context.records = records;
  app.context.rows = await app.run('buildDemandAllocationRows(records, "b2b")');
  app.run('state.demandRows = rows');
  return app;
}

function edit(app, rowIndex, field, value) {
  app.context.editId = app.context.rows[rowIndex].rowId;
  app.context.editField = field;
  app.context.editValue = value;
  app.run('applyB2bEdit(editId, editField, editValue)');
}

function effective(app) { return app.run('getEffectiveDemandRows()'); }
function validation(app) { return app.run('b2bValidationIssues()'); }

test('2B 装箱明细从 B5 读表头，按文件名补申请人和备货号，合装逐行保留', async () => {
  const records = fixture();
  const oa = 'MDST-GYLTB20261221001';
  records.demand = record({ 装箱明细: [
    [], [null, '装箱清单', '测试', '客户', '说明', '总箱数', 7],
    [null, '装箱明细', '单装箱数', 6, '', '合装箱数', 1], [],
    [null, '箱号', '物料编码', '型号', '产品名称及规格', '数量（个）', '装箱方式'],
    [null, '第 1 箱', '0001', '型号甲', '产品甲', { t: 'n', v: 1.25, z: '0' }, '一件一箱'],
    [null, '第 7 箱', '0003', '型号乙', '产品乙', 0, '小件合装'],
    [null, '第 7 箱', '0202', '型号丙', '产品丙', null, '合装，数量待确认'],
    [null, '合计', '', '', '', { t: 'n', f: 'SUM(F6:F8)', v: 1.25 }],
  ] }, `申请甲+客户甲+${oa}.xlsx`);
  const app = await prepared(records);
  const rows = effective(app);
  assert.deepEqual(Array.from(rows, r => r.sourceRowNumber), [6, 7, 8]);
  assert(rows.every(r => r.applicant === '申请甲' && r.businessUnit === '海外事业一部' && r.oaProcessNo === oa));
  assert.deepEqual(Array.from(rows, r => r.quantityNumber), [1.25, 0, NaN]);
  assert.equal(rows[1].materialName, '产品乙');
  assert.equal(rows[1].sku, '', '型号不能当 SKU');
  assert.deepEqual([rows[2].sku, rows[2].materialCodeValid, rows[2].buyer, rows[2].materialCode], ['DIM-2', '否', '', '']);
  assert.equal(validation(app).length, 1);
  assert.match(validation(app)[0].message, /装箱明细 第 8 行/);
  app.context.window.JSZip = {};
  app.context.writeStyledDetailWorkbook = async book => { app.context.review = book.Sheets.待核对; };
  app.run('state.filters.get("materialCodeValid").add("是"); state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
  const button = app.elements.get('#downloadReviewButton');
  assert.equal(button.textContent, '导出本类全部待核对（1）');
  assert.equal(button.disabled, false);
  await app.run('downloadReviewWorkbook()');
  const review = XLSX.utils.sheet_to_json(app.context.review, { header: 1, defval: '' });
  assert.deepEqual(review[1], [oa, '申请甲', '0202', 'DIM-2', '维度名称二', '']);
  app.run('state.filters.get("materialCodeValid").clear()');
  edit(app, 2, 'quantity', '3');
  assert.equal(validation(app).length, 0);
  const { workbook } = app.run('buildDetailWorkbook(getFilteredDemandRows(), true, B2B_COLUMNS)');
  const saved = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
  const data = XLSX.utils.sheet_to_json(saved.Sheets.汇总, { header: 1 }).slice(1);
  assert.equal(data.length, 3);
  assert(data.every(row => row[3] === '申请甲' && row[10] === oa));
  assert.equal(data.reduce((n, row) => n + row[9], 0), 4.25);
});

test('2B 运营和备货号分别补空，保留明细和手填值，不从多个编号中猜测', async () => {
  const records = fixture(), oa = 'MDST-GYLTB20261221002';
  const table = { 明细: [
    ['物料编码', '数量(个)', '运营', 'OA备货号'],
    ['0001', 1, '申请乙', ''], ['0002', 2, '', '原编号'],
  ] };
  records.demand = record(table, `申请甲 ＋ 测试客户 ＋ ${oa} (1).xlsx`);
  const app = await prepared(records);
  assert.deepEqual(Array.from(effective(app), r => [r.applicant, r.oaProcessNo]), [['申请乙', oa], ['申请甲', '原编号']]);
  edit(app, 0, 'oaProcessNo', '手填编号');
  edit(app, 1, 'applicant', '手填运营');
  app.run('applyB2bBulk({applicant:"批量", oaProcessNo:"批量"})');
  assert.deepEqual(Array.from(effective(app), r => [r.applicant, r.oaProcessNo]), [['申请乙', '手填编号'], ['手填运营', '原编号']]);
  records.demand = record(table, `申请甲+客户甲+${oa}+MDST-GYLTB20261221003.xlsx`);
  const other = await prepared(records);
  assert.equal(effective(other)[0].oaProcessNo, '');
  assert.equal(effective(other)[1].applicant, '');
});

test('2B reads source rows once, excludes numeric total and quantity-free auxiliary sheet', async () => {
  const records = fixture();
  const detail = [SAMPLE_HEADER,
    ['M1', 'SOURCE', '源名称', '0001', 'ORDER', 100, '', '徐英', ''],
    ['M1', 'SOURCE', '源名称', '0001', 'ORDER', 184, '', '徐英', ''],
    [], ['', '', '', '', '', { t: 'n', v: 284, f: 'SUM(F2:F3)' }],
  ];
  records.demand = record({ Sheet1: detail, 配件说明: [
    ['SPARE PART SKU', '配件名称', '适用产品 / 产品详情'], ['ORDER', '配件', 'M1'],
  ] });
  const app = await prepared(records);
  assert.equal(app.context.rows.length, 2);
  assert.equal(app.context.rows.reduce((sum, row) => sum + row.quantityNumber, 0), 284);
  assert.deepEqual(Array.from(app.context.rows, row => row.sourceRowNumber), [2, 3]);
  assert.notEqual(app.context.rows[0].rowId, app.context.rows[1].rowId, 'same material must retain independent editing identity');
  assert.deepEqual(Array.from(app.context.rows, row => row.materialCode), ['0101', '0101']);
});

test('2B gives dimensions priority, retains both procurement feedback columns and uses source fallbacks', async () => {
  const app = await prepared();
  const [first, , fallback] = app.context.rows;
  assert.deepEqual([first.buyer, first.sku, first.materialName, first.materialCode], ['李奇', 'DIM-1', '维度名称一', '0101']);
  assert.equal(first.supplierShortName, '供应商甲');
  assert.equal(first.productionCycle, '20天');
  const remarkKey = app.run('B2B_COLUMNS.find(column => column.label === "备注信息").key');
  assert.match(first[remarkKey], /备用配件/);
  assert.match(first[remarkKey], /未交付足够/);
  assert.deepEqual([fallback.buyer, fallback.sku, fallback.materialName], ['操思敏', 'ORDER-3', '源名称三']);
  assert.equal(fallback.quantityNumber, 0);
  assert.equal(fallback.minimumOrderStatus, '满足');
  assert.equal(validation(app).length, 0);
});

test('2B和电控事业部优先匹配花名册，未匹配时保留来源，人工修改不覆盖', async () => {
  for (const category of ['b2b', 'electronic']) {
    const app = loadApp();
    app.context.category = category;
    app.context.records = fixture([
      ['物料编码', '数量', '申请人', '事业部'],
      ['0001', 1, '申请甲', '原表部门'],
      ['0001', 2, '未知人员', '来源保留'],
      ['0001', 0, '', '空姓名来源'],
      ['0001', 3, '未知人员', ''],
      ['0001', 4, '申请乙', ''],
    ]);
    app.context.rows = await app.run('buildDemandAllocationRows(records, category)');
    app.run('state.activeCategory = category; state.demandRows = rows');
    assert.deepEqual(Array.from(effective(app), row => row.businessUnit), ['海外事业一部', '来源保留', '空姓名来源', category === 'electronic' ? '电控生产部' : '', '国内事业部']);
    edit(app, 0, 'applicant', '申请乙');
    assert.equal(effective(app)[0].businessUnit, '国内事业部');
    edit(app, 0, 'businessUnit', '人工确认部门');
    edit(app, 0, 'applicant', '申请甲');
    assert.equal(effective(app)[0].businessUnit, '人工确认部门');
    edit(app, 0, 'businessUnit', '');
    app.run('refreshB2bRow(rows[0])');
    assert.equal(effective(app)[0].businessUnit, '', 'explicit manual blank remains unchanged');
  }
});

test('2B falls back from blank 下单sku to SKU and retains rows with missing or invalid quantities', async () => {
  const app = await prepared(fixture([SAMPLE_HEADER,
    ['M3', 'SOURCE-3', '源名称', '0003', '', '', '', '操思敏', ''],
    ['M1', 'SOURCE-1', '源名称', '0001', '', '不是数字', '', '徐英', ''],
  ]));
  assert.equal(app.context.rows.length, 2);
  assert.equal(app.context.rows[0].sku, 'SOURCE-3');
  assert(app.context.rows.every(row => !Number.isFinite(row.quantityNumber)), 'blank and invalid quantities are not zero');
  assert.equal(new Set(Array.from(validation(app), issue => issue.rowId)).size, 2);
  for (const issue of validation(app)) assert.equal(issue.field, 'quantity');
});

test('editing a corrected code updates unmodified dimension fields and preserves explicit overrides', async () => {
  const app = await prepared();
  edit(app, 0, 'buyer', '手动采购人');
  edit(app, 0, 'materialName', '');
  edit(app, 0, 'materialCode', '0202');
  const row = effective(app)[0];
  assert.deepEqual([row.buyer, row.materialName, row.sku, row.supplierShortName], ['手动采购人', '', 'DIM-2', '供应商乙']);
  assert.equal(row.materialCode, '0202');
  assert.equal(row.oaMaterialCode, '0001', 'source key is retained separately from manual corrected code');
  assert.equal(row.productionCycle, '30天');
  assert.equal(Number(row.minimumOrderQuantity), 2);
  assert.equal(row.minimumOrderStatus, '满足');
  assert.equal(row.materialCodeValid, '是');
  assert.equal(effective(app)[1].materialCode, '0101', 'editing one source row does not modify same-material sibling');
});

test('unmatched manual code clears stale automatic fields but keeps deliberate manual values', async () => {
  const app = await prepared();
  edit(app, 0, 'supplierShortName', '人工供应商');
  edit(app, 0, 'materialCode', '999999');
  const row = effective(app)[0];
  assert.equal(row.materialCode, '999999');
  assert.equal(row.supplierShortName, '人工供应商');
  assert.equal(row.sku, '', 'old-code automatic SKU cannot leak into new material');
  assert.equal(row.productionCycle, '');
  assert(row.materialCodeIssue, 'unmatched lookup must remain visible');
  assert.notEqual(row.materialCodeValid, '是');
});

test('quantity and MOQ edits recalculate exact decimals, zero values and minimum-order state', async () => {
  const app = await prepared();
  edit(app, 0, 'quantity', '1.25');
  edit(app, 0, 'minimumOrderQuantity', '1.5');
  assert.equal(effective(app)[0].quantityNumber, 1.25);
  assert.equal(effective(app)[0].minimumOrderStatus, '不满足');
  edit(app, 0, 'quantity', '1.5');
  assert.equal(effective(app)[0].minimumOrderStatus, '满足');
  edit(app, 0, 'quantity', '0');
  edit(app, 0, 'minimumOrderQuantity', '0');
  assert.equal(effective(app)[0].quantityNumber, 0);
  assert.equal(effective(app)[0].minimumOrderStatus, '满足');
  assert.equal(validation(app).length, 0);
});

test('invalid numeric and date edits remain visible and disable download until corrected', async () => {
  const app = await prepared();
  for (const [field, value] of [['quantity', 'abc'], ['supplierDeliveryDate', '2026-02-30'], ['minimumOrderQuantity', 'NaN'], ['requiredReadyDate', '2026-02-30']]) {
    edit(app, 0, field, value);
  }
  const fields = new Set(Array.from(validation(app), issue => issue.field));
  for (const field of ['quantity', 'supplierDeliveryDate', 'minimumOrderQuantity', 'requiredReadyDate']) assert(fields.has(field));
  app.run('state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
  assert.equal(app.elements.get('#downloadDetailButton').disabled, true);
  assert.equal(app.elements.get('#downloadBuyerWorkbookButton').disabled, true);
  for (const [field, value] of [['quantity', '0'], ['supplierDeliveryDate', '2026-12-03'], ['minimumOrderQuantity', '0'], ['requiredReadyDate', '2026-12-01']]) {
    edit(app, 0, field, value);
  }
  assert.equal(validation(app).length, 0);
  app.run('state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
  assert.equal(app.elements.get('#downloadDetailButton').disabled, false);
  assert.equal(app.elements.get('#downloadBuyerWorkbookButton').disabled, false);
});

test('batch fill covers filtered-out rows and only fills blanks across five editable fields', async () => {
  const app = await prepared();
  edit(app, 0, 'businessUnit', '已填事业部');
  edit(app, 0, 'applicant', '已填申请人');
  edit(app, 0, 'purchaseEntity', '已填采购主体');
  edit(app, 0, 'oaProcessNo', '原OA号');
  edit(app, 0, 'requiredReadyDate', '2026-12-02');
  app.run('state.filters.get("businessUnit").add("已填事业部"); state.currentPage = 2');
  app.context.bulk = {
    businessUnit: '批量事业部', applicant: '批量申请人', purchaseEntity: '批量主体',
    oaProcessNo: 'BATCH-OA', requiredReadyDate: '2026-12-25',
  };
  app.run('applyB2bBulk(bulk)');
  const rows = effective(app);
  assert.deepEqual([rows[0].businessUnit, rows[0].applicant, rows[0].purchaseEntity, rows[0].oaProcessNo, rows[0].requiredReadyDate],
    ['已填事业部', '已填申请人', '已填采购主体', '原OA号', '2026-12-02']);
  assert.deepEqual(Array.from(rows.slice(1), row => [row.businessUnit, row.applicant, row.purchaseEntity, row.oaProcessNo, row.requiredReadyDate]), [
    ['批量事业部', '批量申请人', '批量主体', 'BATCH-OA', '2026-12-25'],
    ['批量事业部', '批量申请人', '批量主体', 'BATCH-OA', '2026-12-25'],
  ]);
  app.run('rebuildFilterOptions()');
  assert(app.run('state.filterOptions.businessUnit.includes("批量事业部")'));
});

test('edited buyer and applicant drive grouping and export naming instead of stale source data', async () => {
  const app = await prepared();
  edit(app, 0, 'buyer', '新采购人');
  edit(app, 0, 'applicant', '新申请人');
  app.context.exportRows = [effective(app)[0]];
  const name = app.run('allocationFileName(exportRows, "2B订单", "2026-11-30")');
  assert.match(name, /2B订单\+新申请人$/);
  const { workbook } = app.run('buildDetailWorkbook(exportRows, true, B2B_COLUMNS)');
  assert.deepEqual(Array.from(workbook.SheetNames), ['汇总']);
});

test('both 2B workbook modes have the same 21 columns and manual feedback dates without TODAY formulas', async () => {
  const app = await prepared();
  const expected = ['采购单订单下单人', '是否新加坡公司下单', '事业部', '申请人', '采购主体', '供应商简称', '正确物料编码', 'SKU', '名称', '数量', '0A备货号', '采购分工明细是否存在', '交付天数', '供应商反馈交期', '采购单订单号', '供应商备注', '要求货好时间', '起订量', '生产周期', '起订量是否满足', '备注信息'];
  edit(app, 0, 'quantity', '2.5');
  edit(app, 0, 'supplierDeliveryDate', '2026-12-03');
  edit(app, 0, 'supplierRemarks', '供应商确认分两次交货');
  app.run('state.demandRows[0].todayDate = "2026-11-30"; state.demandRows[0].deliveryDays = 99');
  app.run('exportRows = getFilteredDemandRows()');
  for (const combined of [false, true]) {
    const { workbook } = app.run(`buildDetailWorkbook(exportRows, ${combined}, B2B_COLUMNS)`);
    const result = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
    const rows = [];
    for (const name of result.SheetNames) {
      const sheet = result.Sheets[name];
      const table = XLSX.utils.sheet_to_json(sheet, { header: 1 });
      assert.deepEqual(table[0], expected);
      assert.equal(sheet['!autofilter'].ref, sheet['!ref']);
      assert.equal(XLSX.utils.decode_range(sheet['!ref']).e.c, 20);
      assert.equal(sheet.G2.t, 's');
      assert.match(sheet.G2.v, /^0/);
      assert.equal(sheet.J2.t, 'n');
      for (const [address, cell] of Object.entries(sheet)) {
        if (cell.f) { assert.match(address,/^N/); assert.doesNotMatch(cell.f,/TODAY/); }
        if (address.startsWith('N') && sheet['J'+address.slice(1)]?.v===2.5) assert.equal(cell.f,undefined,'手选交期保留');
      }
      rows.push(...table.slice(1));
    }
    assert.equal(rows.length, 3);
    assert.equal(rows.reduce((total, row) => total + row[9], 0), 5.5);
    assert.equal(XLSX.SSF.format('yyyy-mm-dd',rows.find(row => row[9] === 2.5)[13]), '2026-12-03');
    assert.equal(rows.find(row => row[9] === 2.5)[15], '供应商确认分两次交货');
  }
});

test('2B reads native Excel dates independently of their two-digit-year display format', async () => {
  const serial = (Date.UTC(2026, 11, 1) - Date.UTC(1899, 11, 30)) / 86400000;
  const records = fixture([
    ['物料编码', '数量', '要求货好时间', '供应商反馈交期'],
    ['0001', 1, { t: 'n', v: serial, z: 'm/d/yy' }, { t: 'n', v: serial + 1, z: 'm/d/yy' }],
  ]);
  // Verify the fixture actually uses the previously unrecognized rendered text.
  const input = XLSX.read(await records.demand.file.arrayBuffer(), { type: 'buffer', cellNF: true });
  assert.equal(input.Sheets.Sheet1.C2.w, '12/1/26');
  const app = await prepared(records);
  assert.equal(effective(app)[0].requiredReadyDate, '2026-12-01');
  assert.equal(effective(app)[0].supplierDeliveryDate, '2026-12-02');
  assert.equal(validation(app).length, 0);
  app.run('exportRows = getFilteredDemandRows()');
  const { workbook } = app.run('buildDetailWorkbook(exportRows, false, B2B_COLUMNS)');
  const output = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
  assert.equal(output.Sheets[output.SheetNames[0]].Q2.v, '2026-12-01');
  assert.equal(XLSX.SSF.format('yyyy-mm-dd',output.Sheets[output.SheetNames[0]].N2.v), '2026-12-02');
  assert.equal(output.Sheets[output.SheetNames[0]].N2.f, undefined);
});

test('2B uses underlying quantity and MOQ values rather than rounded display strings', async () => {
  const records = fixture([
    ['物料编码', '数量'],
    ['0001', { t: 'n', v: 1.25, z: '0' }],
    ['0001', { t: 'n', v: 0, z: '0' }],
  ]);
  records.purchaseDivision = record({ 产品线明细: [
    ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量'],
    ['0001', '0101', '李奇', '供应商甲', { t: 'n', v: 1.2, z: '0' }],
  ] }, '分工.xlsx', 'file-2');
  const app = await prepared(records);
  assert.deepEqual(Array.from(effective(app), row => row.quantityNumber), [1.25, 0]);
  assert.equal(Number(effective(app)[0].minimumOrderQuantity), 1.2);
  assert.deepEqual(Array.from(effective(app), row => row.minimumOrderStatus), ['满足', '不满足']);
  assert.equal(validation(app).length, 0);
  app.run('exportRows = getFilteredDemandRows()');
  const { workbook } = app.run('buildDetailWorkbook(exportRows, false, B2B_COLUMNS)');
  const output = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
  const sheet = output.Sheets[output.SheetNames[0]];
  assert.equal(sheet.J2.v, 1.25);
  assert.equal(sheet.R2.v, 1.2);
});

test('manual supplier feedback and its separate remarks survive code changes, batch fill and category switching', async () => {
  const app = await prepared();
  const initialNote = effective(app)[0].stockReason;
  assert.equal(effective(app)[0].supplierDeliveryDate, '');
  assert.equal(effective(app)[0].supplierRemarks, '');
  assert.equal(validation(app).length, 0, 'blank manual feedback date is allowed');
  edit(app, 0, 'supplierDeliveryDate', '2026年12月8日');
  edit(app, 0, 'supplierRemarks', '本批先发，余货待确认');
  edit(app, 0, 'materialCode', '0202');
  app.context.bulk = { businessUnit: '批量事业部', requiredReadyDate: '2026-12-25' };
  app.run('applyB2bBulk(bulk)');
  app.run('state.categoryViews.get("regular").dirty = false; renderShell = () => {}');
  await app.run('switchCategory("regular")');
  await app.run('switchCategory("b2b")');
  const row = effective(app)[0];
  assert.equal(row.supplierDeliveryDate, '2026-12-08');
  assert.equal(row.supplierRemarks, '本批先发，余货待确认');
  assert.equal(row.stockReason, initialNote, 'supplier remarks do not overwrite original procurement feedback');
  assert.equal(row.requiredReadyDate, '2026-12-25');
  assert.equal(validation(app).length, 0);
});

test('source supplier feedback date and remarks are retained independently from procurement notes', async () => {
  const app = await prepared(fixture([
    ['物料编码', '数量', '供应商反馈交期', '供应商备注', '采购反馈'],
    ['0001', 1, '2026/12/12', '供应商提醒提前订车', '原采购备注'],
    ['0002', 1, '', '', '第二笔采购备注'],
  ]));
  assert.equal(effective(app)[0].supplierDeliveryDate, '2026-12-12');
  assert.equal(effective(app)[0].supplierRemarks, '供应商提醒提前订车');
  assert.equal(effective(app)[0].stockReason, '原采购备注');
  assert.equal(effective(app)[1].supplierDeliveryDate, '');
  assert.equal(effective(app)[1].supplierRemarks, '');
  assert.equal(validation(app).length, 0);
});

test('restoring the original corrected code restores its original OA-code-scoped division match', async () => {
  const records = fixture();
  records.purchaseDivision = record({ 产品线明细: [
    ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量', '生产周期'],
    ['0001', '0101', '李奇', '供应商甲', 5, '20天'],
    ['0099', '0101', '徐英', '供应商乙', 10, '40天'],
    ['0002', '0202', '邢芳芳', '供应商丙', 2, '30天'],
    ['0003', '0303', '操思敏', '供应商丁', 0, ''],
  ] }, '分工.xlsx', 'file-2');
  const app = await prepared(records);
  assert.equal(effective(app)[0].supplierShortName, '供应商甲');
  edit(app, 0, 'materialCode', '0202');
  assert.equal(effective(app)[0].supplierShortName, '供应商丙');
  edit(app, 0, 'materialCode', '0101');
  const row = effective(app)[0];
  assert.deepEqual([row.buyer, row.supplierShortName, row.productionCycle], ['李奇', '供应商甲', '20天']);
  assert.equal(Number(row.minimumOrderQuantity), 5);
  assert.equal(row.materialCodeIssue, '');
  assert.equal(row.materialCodeValid, '是');
});

test('quantity-only detail is retained unless a total label or formula proves it is a summary', async () => {
  const app = await prepared(fixture([
    ['物料编码', '数量'],
    ['0001', 2],
    ['', 5],
    ['0002', 3],
    ['', { t: 'n', v: 10, f: 'SUM(B2:B4)' }],
    ['合计', 10],
  ]));
  assert.deepEqual(Array.from(effective(app), row => row.sourceRowNumber), [2, 3, 4]);
  assert.deepEqual(Array.from(effective(app), row => row.quantityNumber), [2, 5, 3]);
  assert.equal(effective(app).reduce((total, row) => total + row.quantityNumber, 0), 10);
  assert.match(effective(app)[1].materialCodeIssue, /物料编码|采购分工/);
  assert.notEqual(effective(app)[1].materialCodeValid, '是');
});
