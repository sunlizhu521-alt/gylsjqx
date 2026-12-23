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
  vm.runInContext('state.dirty = false', context); // Export unit fixtures represent a completed calculation.
  // Unit checks inspect the workbook passed to the styled writer; browser checks verify the actual ZIP/styles.
  context.window.JSZip = {};
  context.writeStyledDetailWorkbook = async (workbook, shapes, filename) => context.window.XLSX.writeFile(workbook, filename);
  return { context, elements, run: (code) => vm.runInContext(code, context) };
}

function allocationRecord(rows, sheetName = '需求') {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), sheetName);
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  return { name: `${sheetName}.xlsx`, file: { name: `${sheetName}.xlsx`, arrayBuffer: async () => bytes } };
}

test('四类正式下载都在反馈交期后保留唯一的采购单订单号，备注和原编码不串列', () => {
  const { context, run } = loadApp();
  context.rows = [
    { deliveryDays: 0, purchaseOrderNo: '000123', supplierRemarks: '第一批', oaMaterialCode: '0008' },
    { supplierDeliveryDate: '2026-12-24', supplierRemarks: '第二批' },
  ];
  for (const category of ['regular', 'b2b', 'electronic', 'parts']) {
    context.category = category;
    run('state.activeCategory = category');
    for (const combined of [false, true]) {
      context.combined = combined;
      const { workbook } = run('buildDetailWorkbook(rows, combined, usesRowEditor() ? getEditorColumns() : undefined)');
      const book = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
      const sheet = book.Sheets[book.SheetNames[0]];
      const [header, first, second] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      const date = header.indexOf('供应商反馈交期'), order = date + 1;
      assert.equal(header[order], '采购单订单号', category);
      assert.equal(header.filter(label => /^采购(?:单)?订单号$/.test(label)).length, 1);
      assert.equal(sheet[XLSX.utils.encode_cell({ r: 1, c: order })].z, '@');
      assert.deepEqual([first[order], second[order]], ['000123', '']);
      const note = header.indexOf('供应商备注');
      assert.deepEqual([first[note], second[note]], ['第一批', '第二批']);
      if (combined && ['regular', 'parts'].includes(category)) {
        assert.equal(header[order + 1], '备货OA的物料编码');
        assert.equal(first[order + 1], '0008');
      }
    }
  }
});

test('四类待核对仅导出指定六列，跨筛选分页并保留编号、SKU、品名、零值和未知数量', async () => {
  for (const category of ['regular', 'b2b', 'electronic', 'parts']) {
    const { context, elements, run } = loadApp();
    context.category = category;
    context.rows = Array.from({ length: 23 }, (_, i) => ({
      materialCodeValid: i < 21 ? '待核对' : i === 21 ? '是' : '否',
      materialCode: '', oaMaterialCode: '000' + i, quantityNumber: i === 0 ? 0 : i === 1 ? NaN : 1.5,
      oaProcessNo: '000123', applicant: '申请人甲', sku: i === 1 ? '' : '手填SKU', sourceSku: '原始SKU',
      materialName: i === 0 ? '已填品名' : '', sourceMaterialName: i === 1 ? '原始品名' : '',
      quantity: i === 1 ? '' : undefined, materialCodeIssue: '正确物料编码冲突',
      supplierDeliveryDate: '2026-12-20', supplierRemarks: '人工保留', purchaseOrderNo: '000123',
      specification: '规格甲', unit: '件',
      sourceRows: [{ sourceFile: '原表.xlsx', sourceSheet: '需求', sourceRowNumber: i + 2 },
        { sourceFile: '第二份.xlsx', sourceSheet: '需求二', sourceRowNumber: i + 100 }],
    }));
    const before = JSON.stringify(context.rows);
    context.writeStyledDetailWorkbook = async (book, shapes, name) => { context.exported = { book, shapes, name }; };
    run('state.activeCategory = category; state.demandRows = rows; state.filteredRows = []; state.currentPage = 2; state.purchaseEntityOverride = "手填主体"; updateDemandMetrics()');
    assert.equal(elements.get('#downloadDetailButton').disabled, true);
    assert.equal(elements.get('#downloadReviewButton').disabled, false);
    const expected = category === 'b2b' ? 22 : 21;
    assert.equal(elements.get('#downloadReviewButton').textContent, `导出本类全部待核对（${expected}）`);
    await run('downloadReviewWorkbook()');
    const { book, shapes, name } = context.exported;
    assert.deepEqual(Array.from(book.SheetNames), ['待核对']);
    const sheet = book.Sheets['待核对'], data = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const value = (row, label) => data[row][data[0].indexOf(label)];
    assert.deepEqual(Array.from(data[0]), ['流程编号', '申请人', '识别码', 'SKU', '品名', '数量']);
    assert.equal(sheet['!ref'], `A1:F${expected + 1}`);
    assert.equal(data.length, expected + 1);
    assert.equal(data.some(row => row[2] === '00021'), false, '已匹配的明细不导出');
    assert.equal(data.some(row => row[2] === '00022'), category === 'b2b', '2B 额外导出未找到分工的明细');
    assert.equal(value(1, '数量'), 0); assert.equal(value(2, '数量'), ''); assert.equal(value(3, '数量'), 1.5);
    assert.equal(value(1, '流程编号'), '000123');
    assert.equal(value(1, '申请人'), '申请人甲');
    assert.equal(value(1, '识别码'), '0000');
    assert.equal(value(1, 'SKU'), '手填SKU');
    assert.equal(value(2, 'SKU'), '原始SKU');
    assert.equal(value(1, '品名'), '已填品名');
    assert.equal(value(2, '品名'), '原始品名');
    assert.equal(value(3, '品名'), '');
    assert.equal(sheet['!autofilter'].ref, sheet['!ref']);
    assert.equal(shapes[0].review, true);
    assert.match(name, /-待核对.xlsx$/);
    assert.equal(Object.values(sheet).some(cell => cell?.f), false);
    assert.equal(JSON.stringify(context.rows), before);
    assert.equal(run('state.exporting'), false);
  }
});

test('待核对导出无记录、重新计算中或文件更新中不下载', async () => {
  const { context, elements, run } = loadApp();
  let writes = 0;
  context.writeStyledDetailWorkbook = async () => { writes++; };
  run('updateDemandMetrics()');
  assert.equal(elements.get('#downloadReviewButton').disabled, true);
  await run('downloadReviewWorkbook()');
  run('state.demandRows = [{materialCodeValid:"待核对"}]');
  for (const flag of ['state.dirty', 'state.loading', 'state.exporting', 'libraryPending']) {
    run(`${flag} = 1; updateDemandMetrics()`);
    assert.equal(Boolean(elements.get('#downloadReviewButton').disabled), true, flag);
    await run('downloadReviewWorkbook()');
    run(`${flag} = 0`);
  }
  assert.equal(writes, 0);
  context.window.JSZip = undefined;
  const alerts = [];
  context.window.alert = message => alerts.push(message);
  run('updateDemandMetrics()');
  assert.equal(elements.get('#downloadReviewButton').disabled, true);
  await run('downloadReviewWorkbook()');
  assert.match(alerts[0], /组件未加载/);
});

test('待核对导出失败恢复按钮，生成中切换类别不混入其他类别', async () => {
  const { context, elements, run } = loadApp();
  let release;
  const pending = new Promise(resolve => { release = resolve; });
  let captured;
  context.writeStyledDetailWorkbook = async (book, shapes, name) => { captured = { book, name }; await pending; throw new Error('合成失败'); };
  context.console = { ...console, error() {} };
  const alerts = [];
  context.window.alert = message => alerts.push(message);
  run('state.demandRows = [{materialCodeValid:"待核对", oaMaterialCode:"A", quantityNumber:0}]');
  const exporting = run('downloadReviewWorkbook()');
  assert.equal(run('state.exporting'), true);
  run('state.activeCategory="parts";state.demandRows=[{materialCodeValid:"待核对",oaMaterialCode:"B"}]');
  release(); await exporting;
  assert.match(captured.name, /常规备货/);
  assert.match(JSON.stringify(captured.book), /"A"/);
  assert.doesNotMatch(JSON.stringify(captured.book), /"B"/);
  assert.match(alerts[0], /合成失败/);
  assert.equal(run('state.exporting'), false);
  assert.equal(elements.get('#downloadReviewButton').disabled, false);
});

test('所有筛选器双向联动，同项可多选，取消条件恢复选项且不修改明细', () => {
  const { context, run } = loadApp();
  context.rows = [
    { materialCode: 'A', businessUnit: '国内', productLine: '轮椅', salesSeries: '系列甲', purchaseGroup: '一组', buyer: '李奇', supplierShortName: '甲供应商', materialCodeValid: '是' },
    { materialCode: 'B', businessUnit: '海外', productLine: '助行器', salesSeries: '系列乙', purchaseGroup: '二组', buyer: '徐英', supplierShortName: '乙供应商', materialCodeValid: '否' },
    { materialCode: 'C', businessUnit: '国内', productLine: '助行器', salesSeries: '系列丙', purchaseGroup: '二组', buyer: '徐英、李奇', supplierShortName: '丙供应商', materialCodeValid: '是' },
  ];
  run('state.demandRows = rows');
  // 任意一项均约束其余六项，包括过去未联动的事业部、供应商和是否存在。
  for (const key of ['businessUnit', 'productLine', 'salesSeries', 'purchaseGroup', 'buyer', 'supplierShortName', 'materialCodeValid']) {
    context.filterKey = key; context.filterValue = context.rows[1][key];
    run('resetAllFilterState();state.filters.get(filterKey).add(filterValue);rebuildFilterOptions()');
    const matching = context.rows.filter(row => row[key].split('、').includes(context.filterValue));
    for (const target of ['businessUnit', 'productLine', 'salesSeries', 'purchaseGroup', 'buyer', 'supplierShortName', 'materialCodeValid']) {
      const expected = [...new Set((target === key ? context.rows : matching).flatMap(row => row[target].split('、')))].sort();
      assert.deepEqual(Array.from(run(`state.filterOptions.${target}`)).sort(), expected, `${key} -> ${target}`);
    }
  }
  run('resetAllFilterState();state.filters.get("businessUnit").add("国内");state.filters.get("buyer").add("李奇");rebuildFilterOptions();pruneFilterSelections()');
  assert.deepEqual(Array.from(run('getFilteredDemandRows()'), row => row.materialCode).sort(), ['A', 'C']);
  assert.deepEqual(Array.from(run('state.filterOptions.buyer')).sort(), ['徐英', '李奇'].sort());
  run('state.filters.get("buyer").add("徐英");rebuildFilterOptions();pruneFilterSelections()');
  assert.equal(run('getFilteredDemandRows().length'), 2);
  run('state.filters.get("businessUnit").clear();rebuildFilterOptions();pruneFilterSelections()');
  assert.equal(run('state.filterOptions.supplierShortName.length'), 3);
  run('resetAllFilterState();rebuildFilterOptions()');
  assert.equal(run('getFilteredDemandRows().length'), 3);
  assert.equal(context.rows.length, 3);
  // 来源刷新使已选值消失后，清除失效选择并立即恢复其他选项。
  run('state.filters.get("buyer").add("已移除人员");rebuildFilterOptions();pruneFilterSelections()');
  assert.equal(run('state.filters.get("buyer").size'), 0);
  assert.equal(run('state.filterOptions.supplierShortName.length'), 3);
});

test('首次缓存读取中切换类别后，各页仍会使用恢复的文件重新计算', async () => {
  const { context, run } = loadApp();
  let release;
  const ready = new Promise(resolve => { release = resolve; });
  context.openDb = async () => ({ close() {} });
  context.getRecord = async () => { await ready; return null; };
  context.renderShell = () => {};
  context.refreshed = [];
  run('refreshDemandDashboard = async () => { refreshed.push(state.activeCategory); state.dirty = false; }');
  const loading = run('refresh()');
  await Promise.resolve();
  // Before cache completion, visiting empty views can mark them as already calculated.
  run('state.activeCategory = "b2b"; state.dirty = false; for (const view of state.categoryViews.values()) view.dirty = false');
  release(); await loading;
  assert.deepEqual(Array.from(context.refreshed), ['b2b']);
  assert.equal(run('state.categoryViews.get("parts").dirty'), true);
  assert.equal(run('state.categoryViews.get("regular").dirty'), true);
});

test('division OA-to-correct mapping drives allocation and exports without mixing suppliers of the corrected code', async () => {
  const { context, run } = loadApp();
  context.records = {
    category: allocationRecord([
      ['物料编码', '', 'SKU', '物料名称', '销售系列', '采购组'],
      ['1935010018', '', 'SKU-1', '正确物料一', '系列一', '组一'],
      ['0002', '', 'SKU-2', '正确物料二', '系列二', '组二'],
    ], '商品'),
    singapore: allocationRecord([['供应商名称', '系列'], ['供应商甲', '系列一']], '新加坡'),
  };
  const division = [
    ['采购组', '备货OA物料编码', ' 正确物料编码 ', '采购下单人', '供应商简称', '供应商名称', '起订量', '物料编码'],
    ['组一', '1935010017', '1935010018', '徐英', '供应商甲', '供应商甲', 5, '错误旧编码'],
    ['组一', '1935010007', '1935010018', '徐英', '供应商甲', '供应商甲', 5, '错误旧编码'],
    ['组二', '0088', '0002', '李奇', '供应商乙', '供应商乙', 6, '错误旧编码'],
    ['其他组', '1935010018', '1935010018', '孙立柱', '其他供应商', '其他供应商', 99, '错误旧编码'],
  ];
  const demand = [
    ['备货OA物料编码', '正确物料编码', '物料编码', '数量', '流程号'],
    ['1935010017', '需求表错误编码', '错误旧编码', 2, 'OA-1'],
    ['1935010007', '需求表错误编码', '错误旧编码', 3.5, 'OA-1'],
    ['1935010017', '需求表错误编码', '错误旧编码', 0, 'OA-1'],
    ['0088', '需求表错误编码', '错误旧编码', 1, 'OA-4'],
  ];
  for (const reverse of [false, true]) {
    context.records.purchaseDivision = allocationRecord(division.map(row => reverse ? [...row].reverse() : row), '产品线明细');
    context.records.demand = allocationRecord(demand.map(row => reverse ? [...row].reverse() : row));
    const rows = await run('buildDemandAllocationRows(records)');
    assert.deepEqual(Array.from(rows, r => [r.materialCode, r.oaMaterialCode, r.quantityNumber, r.buyer, r.sku, r.supplierShortName, r.minimumOrderQuantity, r.minimumOrderStatus, r.singaporeOrder]), [
      ['1935010018', '1935010017、1935010007', 5.5, '徐英', 'SKU-1', '供应商甲', '5', '满足', '是'],
      ['0002', '0088', 1, '李奇', 'SKU-2', '供应商乙', '6', '不满足', '否'],
    ]);
    assert.deepEqual(Array.from(rows[0].sourceRows, r => r.oaMaterialCode), ['1935010017', '1935010007', '1935010017']);
    context.rows = rows;
    for (const combined of [false, true]) {
      const { workbook } = run(`buildDetailWorkbook(rows, ${combined})`);
      const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
      const output = reopened.SheetNames.flatMap(name => XLSX.utils.sheet_to_json(reopened.Sheets[name], { header: 1 }).slice(1));
      assert.deepEqual(output.map(row => [row[6], row[9]]).sort(), [['0002', 1], ['1935010018', 5.5]]);
      for (const sheet of Object.values(reopened.Sheets)) {
        assert.equal(sheet.G2.t, 's');
        const labels = XLSX.utils.sheet_to_json(sheet, { header: 1 })[0];
        assert.equal(labels.includes('备货OA的物料编码'), combined);
        if (combined) {
          assert.equal(labels[labels.indexOf('采购单订单号') + 1], '备货OA的物料编码');
          assert.equal(sheet.O2.t, 's');
        }
      }
      if (combined) assert.deepEqual(output.map(row => [row[6], row[14]]).sort(), [['0002', '0088'], ['1935010018', '1935010017、1935010007']]);
    }
  }
});

test('missing, blank, conflicting division mappings retain rows and report demand and division locations', async () => {
  const { context, elements, run } = loadApp();
  context.records = {
    purchaseDivision: allocationRecord([[], ['备货OA物料编码', '正确物料编码', '采购下单人'], [], ['0099', '', '旧采购人']], '产品线明细'),
    demand: allocationRecord([[], ['物料编码', '数量', '申请人', 'SKU', '品名'], [], ['0099', 0, '采购甲', '原始SKU', '原始品名'], ['0099', 1.5, '采购甲'], ['0088', '', '']]),
  };
  let rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows.length, 3);
  assert.deepEqual(Array.from(rows, r => [r.materialCode, r.oaMaterialCode, r.buyer, r.sourceRowNumber, r.materialCodeValid]), [
    ['', '0099', '', 4, '待核对'], ['', '0099', '', 5, '待核对'], ['', '0088', '', 6, '待核对'],
  ]);
  assert.equal(rows[0].quantityNumber, 0);
  assert.equal(rows[0].sourceSku, '原始SKU');
  assert.equal(rows[0].sourceMaterialName, '原始品名');
  assert.equal(rows[0].sku, '', '未确认映射不改变普通分配的 SKU 规则，来源 SKU 仅用于待核对导出');
  assert.equal(rows[1].quantityNumber, 1.5);
  assert(Number.isNaN(rows[2].quantityNumber));
  assert.match(rows[2].materialCodeIssue, /未在.*找到.*0088/);
  context.rows = rows;
  run('state.demandRows = rows; renderMaterialCodeWarnings()');
  const warnings = elements.get('#materialCodeWarnings');
  assert.equal(warnings.hidden, false);
  assert.match(warnings.innerHTML, /需求.xlsx \/ 需求 第 4 行.*分工表“正确物料编码”为空/);
  assert.match(warnings.innerHTML, /产品线明细.xlsx \/ 产品线明细 第 4 行/);
  assert.match(warnings.innerHTML, /3 条物料编码待核对/);
  const { workbook } = run('buildDetailWorkbook(rows, true)');
  assert.equal(XLSX.utils.decode_range(workbook.Sheets.汇总['!ref']).e.r, 3);
  context.records.purchaseDivision = allocationRecord([['备货OA物料编码', '采购下单人'], ['0099', '采购甲']], '产品线明细');
  rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows[0].materialCode, '');
  assert.match(rows[0].materialCodeIssue, /分工表缺少“正确物料编码”列/);
  context.records.purchaseDivision = allocationRecord([['备货OA物料编码', '正确物料编码'], ['0099', '0001'], ['0099', '0002']], '产品线明细');
  rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows[0].materialCode, '');
  assert.match(rows[0].materialCodeIssue, /对应多个正确物料编码.*0001.*0002/);
  context.records.demand = allocationRecord([['正确物料编码', '数量'], ['0001', 2]]);
  rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows[0].materialCode, '');
  assert.equal(rows[0].oaMaterialCode, '', 'demand corrected-code column must not become the original-code key');
  assert.match(rows[0].materialCodeIssue, /缺少原编码列/);
  context.records.demand = allocationRecord([['识别码', '数量'], ['0099', 2]]);
  context.records.purchaseDivision = allocationRecord([['正确物料编码', '备货OA物料编码'], ['0001', '0099'], ['0001', '0099']], '产品线明细');
  rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows[0].materialCode, '0001', 'identical mapping duplicates do not create a conflict');
  assert.equal(rows[0].quantityNumber, 2);
  context.rows = rows;
  run('state.demandRows = rows; renderMaterialCodeWarnings()');
  assert.equal(warnings.hidden, true);
});

test('original purchase group resolves division candidates and merged codes retain all matched suppliers', async () => {
  const { context, run } = loadApp();
  context.records = {
    category: allocationRecord([['物料编码', '采购组'], ['OA-X', '组二']], '商品'),
    purchaseDivision: allocationRecord([
      ['备货OA物料编码', '正确物料编码', '采购组', '采购下单人', '供应商', '生产周期'],
      ['OA-X', '0001', '组一', '采购一', '供应商甲', '15天'],
      ['OA-X', '0002', '组二', '采购二', '供应商乙', '30天'],
      ['0002', '0002', '其他组', '无关采购', '无关供应商', '60天'],
    ], '产品线明细'),
    demand: allocationRecord([['物料编码', '数量'], ['OA-X', 2]]),
  };
  const rows = await run('buildDemandAllocationRows(records)');
  assert.deepEqual(Array.from(rows, row => [row.materialCode, row.buyer, row.supplierShortName, row.quantityNumber]), [['0002', '采购二', '供应商乙', 2]]);
  assert.equal(rows[0].productionCycle, '30天', 'cycle follows the original OA code and matching purchase group');
  context.rows = [{ materialCode: '0002', oaProcessNo: 'OA-1', quantityNumber: 2, supplierNames: ['供应商甲'], salesSeries: '系列甲' }, { materialCode: '0002', oaProcessNo: 'OA-1', quantityNumber: 3, supplierNames: ['供应商乙'], salesSeries: '系列甲' }];
  const merged = run('mergeDemandRowsByMaterial(rows)');
  assert.deepEqual(Array.from(merged[0].supplierNames), ['供应商甲', '供应商乙']);
  context.row = merged[0];
  context.index = new Map([['供应商甲', new Set(['系列甲'])]]);
  assert.equal(run('getSingaporeOrderStatus(row, index)'), '待核对');
});

test('legacy material headers retain original codes for combined download', async () => {
  const { context, run } = loadApp();
  context.records = {};
  for (const header of ['物料编码', '识别码', '物料编号']) {
    context.records.demand = allocationRecord([[header, '数量'], ['00001', 0]]);
    const rows = await run('buildDemandAllocationRows(records)');
    assert.deepEqual(Array.from(rows, r => [r.materialCode, r.oaMaterialCode, r.quantityNumber, r.materialCodeIssue]), [['00001', '00001', 0, '']]);
  }
});

test('新加坡下单按供应商与系列成对匹配，空白及多供应商不猜测', () => {
  const { context, run } = loadApp();
  context.tables = [{ rows: [['系列', '供应商名称'], ['Z12', '供应商甲'], ['AY03', '供应商乙'], ['Z12', '供应商甲'], ['', '']] }];
  run('globalThis.singaporeIndex = buildSingaporeIndex(tables)');
  const status = (suppliers, series) => {
    context.row = { supplierNames: suppliers, salesSeries: series };
    return run('getSingaporeOrderStatus(row, singaporeIndex)');
  };
  assert.equal(status([' 供应商甲 '], ' z12 '), '是');
  assert.equal(status(['供应商甲'], 'AY03'), '否');
  assert.equal(status(['供应商乙'], 'Z12'), '否');
  assert.equal(status(['供应商丙'], 'Z12'), '否');
  assert.equal(status(['供应商甲', '供应商乙'], 'Z12'), '待核对');
  context.row.purchaseEntity = '原采购主体';
  run('applySingaporeOrder(row, singaporeIndex)');
  assert.equal(context.row.purchaseEntity, '原采购主体');
  assert.equal(status(['供应商乙', '供应商丙'], 'Z12'), '否');
  assert.equal(status([], 'Z12'), '待核对');
  assert.equal(status(['供应商甲'], ''), '待核对');
  assert.equal(run('getSingaporeOrderStatus(row, null)'), '');
  run('singaporeIndex.get("供应商乙").add("z12")');
  assert.equal(status(['供应商甲', '供应商乙'], 'Z12'), '是');
});

test('新加坡名录缺表头或配对字段不完整时明确报错，不输出旧判断', () => {
  const { context, run } = loadApp();
  context.tables = [{ rows: [['供应商名称', '备注'], ['供应商甲', 'Z12']] }];
  assert.throws(() => run('buildSingaporeIndex(tables)'), /未找到.*供应商名称.*系列/);
  context.tables = [{ rows: [['供应商名称', '系列'], ['供应商甲', '']], source: { fileName: '新加坡.xlsx', sheetName: '明细' } }];
  assert.throws(() => run('buildSingaporeIndex(tables)'), /新加坡.xlsx.*明细.*第 2 行.*供应商名称或系列为空/);
  context.tables = [{ rows: [['供应商名称', '系列']] }];
  run('globalThis.emptyIndex = buildSingaporeIndex(tables)');
  context.row = { supplierNames: ['供应商甲'], salesSeries: 'Z12' };
  assert.equal(run('getSingaporeOrderStatus(row, emptyIndex)'), '否');
});

test('新加坡文件内容异常时不替换原文件、不丢手填交期备注和筛选', async () => {
  const { context, elements, run } = loadApp();
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([['供应商名称', '系列'], ['供应商甲', '']]), '明细');
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  context.badFile = { name: '错误新加坡.xlsx', size: bytes.length, arrayBuffer: async () => bytes };
  run('state.records.set("file-5", { name: "正确新加坡.xlsx", applied: true }); state.demandRows = [{ materialCode: "001", supplierDeliveryDate: "2026-12-09", supplierRemarks: "已确认", singaporeOrder: "是" }]; state.filters.get("buyer").add("李奇")');
  await run('savePendingFile("file-5", badFile)');
  assert.equal(run('state.records.get("file-5").name'), '正确新加坡.xlsx');
  assert.equal(run('state.demandRows[0].supplierDeliveryDate'), '2026-12-09');
  assert.equal(run('state.demandRows[0].supplierRemarks'), '已确认');
  assert.equal(run('state.demandRows[0].singaporeOrder'), '是');
  assert.equal(run('state.filters.get("buyer").has("李奇")'), true);
  assert.match(elements.get('#libraryState').textContent, /新加坡公司明细未更新，原文件保留.*供应商名称或系列为空/);
});

test('四类备货按分工全称和商品系列锁定新加坡主体，非匹配行保留原主体', async () => {
  const { context, run } = loadApp();
  const record = allocationRecord;
  const entity = 'VOCIC INTERNATIONAL TECHNOLOGY PTE. LTD.';
  context.records = {
    category: record([['物料编码', '销售系列'], ['001', 'Z12'], ['002', 'AY03']], '商品'),
    purchaseDivision: record([['物料编码', '供应商简称', '采购下单人', '供应商名称'], ['001', '甲简称', '李奇', '供应商甲'], ['002', '甲简称', '徐英', '供应商甲']], '产品线明细'),
    demand: record([['物料编码', '数量', '采购主体', '流程号'], ['001', 2, '原采购主体', 'OA-1'], ['001', 0, '原采购主体', 'OA-1'], ['002', 3.5, '原采购主体', 'OA-2']], '需求'),
    singapore: record([['供应商名称', '系列'], ['供应商甲', 'Z12']], 'Dim-新加坡公司下单'),
  };
  for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
    context.category = category;
    const editor = run('state.activeCategory = category; usesRowEditor()');
    const rows = await run('buildDemandAllocationRows(records, category)');
    const expected = [['001', 2, '是', entity], ...(editor ? [['001', 0, '是', entity]] : []), ['002', 3.5, '否', '原采购主体']];
    const values = list => Array.from(list, row => [row.materialCode, row.quantityNumber, row.singaporeOrder, row.purchaseEntity]);
    assert.deepEqual(values(rows), expected, category);
    context.rows = rows;
    run('state.demandRows = rows; state.purchaseEntityOverride = "手填主体"');
    assert.deepEqual(values(run('getFilteredDemandRows()')), expected);
    const firstColumns = ['采购单订单下单人', '是否新加坡公司下单', '事业部'];
    assert.deepEqual(Array.from(run('getPreviewColumns().slice(0, 3)'), c => c.label), firstColumns);
    if (editor) {
      assert.match(run('renderDemandTableRow(rows[0])'), /^<tr><td>.*?<\/td><td>是<\/td>/);
      run('applyB2bEdit(rows[0].rowId, "singaporeOrder", "否", false)');
      assert.equal(rows[0].overrides.singaporeOrder, undefined);
    }
    for (const combined of [false, true]) {
      const { workbook } = run(`buildDetailWorkbook(getFilteredDemandRows(), ${combined}, usesRowEditor() ? getEditorColumns() : undefined)`);
      const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
      const [headers,...data] = XLSX.utils.sheet_to_json(reopened.Sheets[reopened.SheetNames[0]], { header: 1 });
      const columns = ['正确物料编码', '数量', '采购主体'].map(label => headers.indexOf(label));
      assert.deepEqual(data.map(row => columns.map(c => row[c])), expected.map(([code, qty, , company]) => [code, qty, company]));
      assert.deepEqual(headers.slice(0, 3), firstColumns);
      assert.deepEqual(data.map(row => row[1]), expected.map(row => row[2]));
    }
  }
  context.records.singapore = null;
  assert.deepEqual(Array.from(await run('buildDemandAllocationRows(records)'), row => [row.singaporeOrder, row.purchaseEntity]),
    [['', '原采购主体'], ['', '原采购主体']]);
});

test('preview and export table headers, rendered values and exported cells follow the requested order', async () => {
  const { context, run } = loadApp();
  const expected = [
    ['采购单订单下单人', 'buyer'], ['是否新加坡公司下单', 'singaporeOrder'], ['事业部', 'businessUnit'], ['申请人', 'applicant'],
    ['采购主体', 'purchaseEntity'], ['供应商简称', 'supplierShortName'], ['正确物料编码', 'materialCode'], ['SKU', 'sku'],
    ['物料名称', 'materialName'], ['数量', 'quantity'], ['OA备货流程号', 'oaProcessNo'],
    ['采购分工明细是否存在', 'materialCodeValid'],
    ['交付天数', 'deliveryDays'], ['供应商反馈交期', 'supplierDeliveryDate'], ['供应商备注', 'supplierRemarks'], ['采购单订单号', 'purchaseOrderNo'], ['要求货好时间', 'requiredReadyDate'], ['起订量', 'minimumOrderQuantity'],
    ['生产周期', 'productionCycle'], ['起订量是否满足', 'minimumOrderStatus'], ['备货原因', 'stockReason'],
  ];
  const html = fs.readFileSync(path.join(__dirname, '../index.html'), 'utf8');
  const header = html.match(/<table class="detail-table">([\s\S]*?)<\/thead>/)[1];
  assert.deepEqual([...header.matchAll(/<th>(.*?)<\/th>/g)].map(match => match[1]), expected.filter(item => item[1] !== 'stockReason').map(item => item[0]));
  context.row = Object.fromEntries(expected.map(([, key], index) => [key, `value-${index + 1}`]));
  context.row.supplierDeliveryDate = '2026-12-15';
  context.row.deliveryDays = '14';
  const cells = [...run('renderDemandTableRow(row)').matchAll(/<td>(.*?)<\/td>/g)].map(match => match[1].startsWith('<input') ? match[1].match(/value="([^"]*)"/)[1] : match[1].startsWith('<textarea') ? match[1].match(/>(.*?)<\/textarea>/)[1] : match[1]);
  assert.deepEqual(cells, expected.filter(([, key]) => key !== 'stockReason').map(([, key]) => context.row[key]));
  let exported;
  context.window.XLSX.writeFile = (output) => { exported = output; };
  run('state.filteredRows = [row]');
  await run('downloadDetailWorkbook()');
  const output = XLSX.utils.sheet_to_json(exported.Sheets[exported.SheetNames[0]], { header: 1 });
  const downloaded = expected.filter(([, key]) => key !== 'materialCodeValid');
  [downloaded[13], downloaded[14]] = [downloaded[14], downloaded[13]];
  assert.deepEqual(output[0], downloaded.map(item => item[0]));
  assert.equal(XLSX.utils.format_cell(exported.Sheets[exported.SheetNames[0]].M2),'2026年12月15日');
  output[1][12]=context.row.supplierDeliveryDate;
  assert.deepEqual(output[1], downloaded.map(([, key]) => key === 'quantity' ? '' : key === 'deliveryDays' ? 14 : context.row[key]));
});

test('per-buyer workbooks preserve rows, reasons, manual feedback and WPS highlight',()=>{
 const {context,run}=loadApp();
 context.rows=[{buyer:'甲',quantity:0,stockReason:'需要保留',supplierDeliveryDate:'2026-10-23',supplierRemarks:'已确认交货'},{buyer:'甲',quantity:3,stockReason:'另一个原因'}];
 const output=run('buildDetailWorkbook(rows)');
 const w=XLSX.read(XLSX.write(output.workbook,{type:'buffer',bookType:'xlsx'}),{type:'buffer'});
 assert.equal(w.Sheets.备货需求分配明细['!autofilter'].ref, 'A1:T3');
 assert.equal(w.Custprops.KSOReadingLayout,true);assert.equal(w.Sheets.备货需求分配明细.T2.v,'需要保留');assert.equal(w.Sheets.备货需求分配明细.J2.v,0);assert.equal(XLSX.SSF.format('yyyy-mm-dd',w.Sheets.备货需求分配明细.M2.v),'2026-10-23');assert.equal(w.Sheets.备货需求分配明细.M2.f,undefined);assert.equal(w.Sheets.备货需求分配明细.O2.v,'已确认交货');assert.equal(w.Sheets.备货需求分配明细['!ref'],'A1:T3');
});

test('all exported sheets use single-line text, full-text widths and no-wrap centered styles', () => {
  const { context, run } = loadApp();
  const reason = '甲'.repeat(60) + '\r\n' + '乙'.repeat(50);
  context.rows = [
    { buyer: '李奇', materialCode: '0001', materialName: '第一段\n第二段', sku: 'SKU\r型号', stockReason: reason, quantityNumber: 0 },
    { buyer: '徐英', materialCode: '0002', materialName: '一\u2028二\u2029三', stockReason: '', quantityNumber: 1.5 },
  ];
  for (const split of [false, true]) {
    const { workbook } = run(`buildDetailWorkbook(rows, ${split})`);
    assert.equal(workbook.Sheets[workbook.SheetNames[0]]['!cols'][split ? 20 : 19].wch, 223);
    const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellStyles: true });
    const data = reopened.SheetNames.flatMap(name => XLSX.utils.sheet_to_json(reopened.Sheets[name], { header: 1 }).slice(1));
    assert.deepEqual(data.map(row => [row[6], row[7], row[8], row[9], row[split ? 20 : 19]]), [
      ['0001', 'SKU 型号', '第一段 第二段', 0, reason.replace(/\r\n/, ' ')],
      ['0002', '', '一 二 三', 1.5, ''],
    ]);
    for (const name of reopened.SheetNames) {
      for (const cell of Object.values(reopened.Sheets[name])) {
        if (cell?.t === 's') assert(!/[\r\n\u2028\u2029]/.test(cell.v));
      }
    }
  }
  assert.equal(context.rows[0].stockReason, reason, 'source values remain unchanged');
  const alignments = [...run('buildDetailWorkbookStylesXml()').matchAll(/<alignment\b[^>]*\/>/g)].map(match => match[0]);
  assert.equal(alignments.length, 7);
  for (const alignment of alignments) {
    assert.match(alignment, /wrapText="0"/);
    assert.match(alignment, /horizontal="center"/);
    assert.match(alignment, /vertical="center"/);
  }
  const styles=run('buildDetailWorkbookStylesXml()');
  const borders=[...styles.matchAll(/<border>([\s\S]*?)<\/border>/g)].map(match=>match[1]);
  assert.equal(borders.length,2);
  for(const side of ['left','right','top','bottom']) assert.match(borders[1],new RegExp(`<${side} style="thin"><color rgb="FF404040"/>`));
  const xfs=[...styles.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/)[1].matchAll(/<xf\b[^>]*>/g)].map(match=>match[0]);
  assert.equal(xfs.length,8);
  for(const xf of xfs.slice(1)) assert.match(xf,/borderId="1"/);
});

test('export borders cover every field, including blank feedback and formula cells',()=>{
  const {context,run}=loadApp();
  for(const [key,style] of [['supplierShortName','2'],['stockReason','3'],['quantity','4'],['supplierDeliveryDate','7']]) {
    context.key=key;
    assert.equal(run('detailExportStyle(2,key)'),style);
    assert.equal(run('detailExportStyle(1,key)'),'1');
  }
  context.rows=[{buyer:'甲',supplierDeliveryDate:'',supplierRemarks:''}];
  const {workbook}=run('buildDetailWorkbook(rows)'),cell=workbook.Sheets.备货需求分配明细.M2;
  assert.equal(cell.v,'');assert.equal(cell.t,'s');assert.match(cell.f,/ISNUMBER\(L2\)/);

});

test('combined workbook contains only summary rows with unchanged manual feedback', () => {
  const { context, run } = loadApp();
  context.rows = [
    { buyer: '李奇', materialCode: '0001', sku: '001', quantityNumber: 0, stockReason: '原因一', supplierRemarks:'甲确认', supplierDeliveryDate: '2026-11-07' },
    { buyer: '徐英', materialCode: '0002', quantityNumber: 1.5, stockReason: '原因二', supplierRemarks:'乙确认', supplierDeliveryDate: '2026-11-05' },
    { buyer: '李奇', materialCode: '0003', quantity: '', stockReason: '原因三' },
    { buyer: '', materialCode: '0004', quantityNumber: 4 },
  ];
  const { workbook, sheetShapes } = run('buildDetailWorkbook(rows, true)');
  const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellNF: true, cellStyles: true });
  assert.deepEqual(reopened.SheetNames, ['汇总']);
  assert.equal(reopened.SheetNames[0], '汇总');
  const summary = reopened.Sheets.汇总;
  const summaryData = XLSX.utils.sheet_to_json(summary, { header: 1, defval: '' });
  assert.deepEqual(summaryData.slice(1).map(row => [row[0], row[6], row[9]]), [['李奇', '0001', 0], ['徐英', '0002', 1.5], ['李奇', '0003', ''], ['', '0004', 4]]);
  assert.match(summary.M4.f, /ISNUMBER\(L4\)/);
  assert.equal(reopened.Custprops.KSOReadingLayout, true);
  assert.equal(summary.H2.v, '001');
  assert.deepEqual([summary.J2.t, summary.J2.v, summary.J2.z, summary.J3.v, summary.J4.v], ['n', 0, '0', 1.5, '']);
  assert.equal(summary.U4.v, '原因三');
  assert.deepEqual([XLSX.SSF.format('yyyy-mm-dd',summary.M2.v),summary.M2.f,summary.M4.v,XLSX.SSF.format('yyyy-mm-dd',summary.M3.v),summary.M3.f],['2026-11-07',undefined,'','2026-11-05',undefined]);
  assert.equal(summary.M3.t, 'n');assert.equal(summary.M2.t, 'n');
  assert.deepEqual([summary.P2.v,summary.P3.v],['甲确认','乙确认']);
  reopened.SheetNames.forEach((name, index) => {
    const sheet = reopened.Sheets[name];
    assert.equal(sheet['!autofilter'].ref, sheet['!ref']);
    assert.equal(sheet['!cols'].length, 21);
    assert.equal(sheetShapes[index].rowCount, XLSX.utils.decode_range(sheet['!ref']).e.r + 1);
    assert.equal(sheetShapes[index].columnCount, 21);
  });
});

test('combined workbook preserves distinct buyer names as data without creating extra sheets', () => {
  const { context, run } = loadApp();
  context.rows = ['汇总', '', '未填写下单人', '甲/乙', '甲:乙', 'Buyer', 'buyer', '长'.repeat(40) + '甲', '长'.repeat(40) + '乙', "'名字'", '[]:?*\\/'].map((buyer, index) => ({ buyer, materialCode: String(index) }));
  const output = run('buildDetailWorkbook(rows, true)');
  const reopened = XLSX.read(XLSX.write(output.workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
  assert.deepEqual(reopened.SheetNames, ['汇总']);
  const rows = XLSX.utils.sheet_to_json(reopened.Sheets.汇总, { header: 1, defval: '' }).slice(1);
  assert.deepEqual(rows.map(row => [row[0], row[6]]), context.rows.map(row => [row.buyer, row.materialCode]));
});

test('combined download exports only filtered rows and guards empty selection', async () => {
  const { context, run } = loadApp();
  let exported, fileName, alert;
  context.window.XLSX.writeFile = (workbook, name) => { exported = workbook; fileName = name; };
  context.window.alert = message => { alert = message; };
  await run('downloadDetailWorkbook(true)');
  assert.equal(alert, '暂无可下载的明细数据。');
  assert.equal(exported, undefined);
  context.rows = [{ buyer: '李奇', materialCode: '保留' }, { buyer: '徐英', materialCode: '排除' }];
  run('state.demandRows = rows; state.filteredRows = rows.slice(0, 1)');
  await run('downloadDetailWorkbook(true)');
  assert.deepEqual(exported.SheetNames, ['汇总']);
  assert.equal(exported.Sheets.汇总.G2.v, '保留');
  assert.match(fileName, /^\d{4}-\d{2}-\d{2}-合并-常规备货\+未填写申请人\.xlsx$/);
  run('getBeijingToday=()=>"2026-12-11"; state.filenameShortName="12月11日导出合并"; state.filteredRows=[{buyer:"甲",applicant:"倪芷涵",quantityNumber:1},{buyer:"乙",applicant:"薛文乐",quantityNumber:2},{buyer:"",applicant:"赵恬幸",quantityNumber:3},{buyer:"甲",applicant:"倪芷涵",quantityNumber:4}]');
  await run('downloadDetailWorkbook(true)');
  assert.equal(fileName, '2026-12-11-合并-常规备货+倪芷涵&薛文乐&赵恬幸.xlsx');
  assert.deepEqual(exported.SheetNames, ['汇总']);
  assert.equal(XLSX.utils.decode_range(exported.Sheets.汇总['!ref']).e.r, 4);
});

test('missing ZIP exporter blocks every download mode instead of emitting an unstyled workbook',async()=>{
  for(const [combined,buyers] of [[false,['甲']],[true,['甲','乙']],[false,['甲','乙']]]) {
    const {context,run}=loadApp();let message='',writes=0;
    delete context.window.JSZip;
    context.window.alert=text=>{message=text;};
    context.window.XLSX.writeFile=()=>{writes++;};
    context.writeStyledDetailWorkbook=async()=>{writes++;};
    context.rows=buyers.map(buyer=>({buyer,quantityNumber:1}));run('state.filteredRows=rows');
    await run(`downloadDetailWorkbook(${combined})`);
    assert.equal(message,'Excel 导出组件未加载，请刷新页面后重试。');
    assert.equal(writes,0);
  }
});

test('常规备货数量导出使用整数格式，保留原始数值精度、零和空值', async () => {
  const { context, run } = loadApp();
  context.rows = [7, 0, -2, 1.5, Number.MAX_SAFE_INTEGER].map(quantityNumber => ({ quantityNumber, quantity: String(quantityNumber) }));
  context.rows.push({ quantity: '' }, { quantity: 'bad' }, { quantity: '1,234' });
  let exported;
  context.window.XLSX.writeFile = workbook => { exported = workbook; };
  run('state.filteredRows = rows');
  await run('downloadDetailWorkbook()');
  const reopened = XLSX.read(XLSX.write(exported, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellNF: true });
  const sheet = reopened.Sheets[reopened.SheetNames[0]];
  for (const [i, value] of [7, 0, -2, 1.5, Number.MAX_SAFE_INTEGER].entries()) {
    assert.equal(sheet[`J${i + 2}`].t, 'n');
    assert.equal(sheet[`J${i + 2}`].v, value);
    assert.equal(sheet[`J${i + 2}`].z, '0');
  }
  assert.equal(sheet.J7.v, '');
  assert.equal(sheet.J8.v, '');
  assert.equal(sheet.J9.v, 1234);
  assert.match(run('buildDetailWorkbookStylesXml()'), /numFmtId="1"[^>]+applyNumberFormat="1"/);
  assert.match(run('buildDetailWorkbookStylesXml()'), /numFmtId="2"[^>]+applyNumberFormat="1"/);
});

test('常规备货同物料不同OA跨表分开，同OA合计，页面筛选和导出保持数量与来源', async () => {
  const { context, elements, run } = loadApp();
  const workbook = XLSX.utils.book_new();
  const header = ['创建人', '数量', '要求货好时间', '识别码', '流程号', '备货原因', '采购主体'];
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    header,
    ['甲', 3, '2026-10-01', 'TEST-001', 'OA001', '原因甲', '主体甲'],
    ['甲', 2, '2026-10-01', 'TEST-001', 'OA001', '原因甲', '主体甲'],
    ['甲', 4, '2026-10-01', 'TEST-002', 'OA003', '', ''],
  ]), '需求一');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    header, ['乙', 5, '2026-10-02', 'TEST-001', 'OA002', '原因乙', '主体乙'],
  ]), '需求二');
  const division = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(division, XLSX.utils.aoa_to_sheet([
    ['物料编码', '采购单订单下单人', '供应商简称', '起订量'],
    ['TEST-001', '采购甲', '供应商甲', 8],
  ]), '产品线明细');
  const record = (wb) => {
    const bytes = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    return { name: 'synthetic.xlsx', file: { name: 'synthetic.xlsx', arrayBuffer: async () => bytes } };
  };
  context.records = { demand: record(workbook), purchaseDivision: record(division) };
  const rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows.length, 3);
  assert.equal(rows[0].oaProcessNo, 'OA001');
  assert.equal(rows[0].quantityNumber, 5);
  assert.equal(rows[0].minimumOrderStatus, '不满足');
  assert.equal(rows[0].applicant, '甲');
  assert.equal(rows[0].requiredReadyDate, '2026-10-01');
  assert.equal(rows[0].stockReason, '原因甲');
  assert.equal(rows[0].purchaseEntity, '主体甲');
  assert.deepEqual(Array.from(rows[0].sourceRows, row => [row.sourceSheet, row.sourceRowNumber, row.oaProcessNo, row.quantityNumber]), [['需求一', 2, 'OA001', 3], ['需求一', 3, 'OA001', 2]]);
  assert.equal(rows[0].supplierDeliveryDate, '');
  assert.equal(rows[0].purchaseOrderNo, '');
  assert.equal(rows[1].quantityNumber, 4);
  assert.deepEqual([rows[2].oaProcessNo, rows[2].quantityNumber, rows[2].applicant, rows[2].requiredReadyDate, rows[2].stockReason, rows[2].purchaseEntity], ['OA002', 5, '乙', '2026-10-02', '原因乙', '主体乙']);
  assert.equal(rows[2].sourceRows.length, 1);
  assert.equal(rows[2].sourceRows[0].sourceSheet, '需求二');
  context.rows = rows;
  run('state.demandRows = rows; state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '14');
  assert.match(run('renderDemandTableRow(rows[0])'), /OA001/);
  assert.doesNotMatch(run('renderDemandTableRow(rows[0])'), /OA002/);
  run('state.filters.set("buyer", new Set(["采购甲"])); state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '10');
  let exported;
  context.window.XLSX.writeFile = (output) => { exported = output; };
  await run('downloadDetailWorkbook()');
  assert.deepEqual(exported.SheetNames, ['备货需求分配明细']);
  const output = XLSX.utils.sheet_to_json(exported.Sheets['备货需求分配明细'], { header: 1 });
  assert.equal(output.length, 3);
  assert.deepEqual(output.slice(1).map(row => row[output[0].indexOf('数量')]), [5, 5]);
  assert.equal(output[1][output[0].indexOf('起订量')], '8');
  assert.equal(output[1][output[0].indexOf('起订量是否满足')], '不满足');
  assert.deepEqual(output.slice(1).map(row => row[output[0].indexOf('OA备货流程号')]), ['OA001', 'OA002']);
  assert.equal(output[1][output[0].indexOf('采购单订单号')], '');
});

test('business unit and corrected code jointly determine rows, quantities, MOQ and both exports', async () => {
  const { context, run } = loadApp();
  context.records = {
    purchaseDivision: allocationRecord([
      ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量'],
      ['OA-A', '0001', '李奇', '供应商甲', 10],
      ['OA-B', '0001', '李奇', '供应商甲', 10],
      ['OA-C', '0002', '李奇', '供应商甲', 10],
    ], '产品线明细'),
    roster: allocationRecord([['姓名', '一级部门'], ['甲', '海外事业一部'], ['乙', '国内事业部'], ['丙', '海外事业一部']], '花名册'),
    demand: allocationRecord([
      ['物料编码', '数量', '申请人', '流程号'],
      ['OA-A', 3, '甲', '流程一'], ['OA-B', 4, '丙', '流程二'],
      ['OA-A', 8, '乙', '流程三'], ['OA-A', 0, '乙', '流程四'],
      ['OA-A', 1.5, '未知人员', '流程五'], ['OA-C', 10, '甲', '流程六'],
    ]),
  };
  const rows = await run('buildDemandAllocationRows(records)');
  const expected = [['海外事业一部', '0001', 3], ['海外事业一部', '0001', 4], ['国内事业部', '0001', 8], ['国内事业部', '0001', 0], ['', '0001', 1.5], ['海外事业一部', '0002', 10]];
  assert.deepEqual(Array.from(rows, r => [r.businessUnit, r.materialCode, r.quantityNumber]), expected);
  assert.deepEqual(Array.from(rows, r => r.oaProcessNo), ['流程一', '流程二', '流程三', '流程四', '流程五', '流程六']);
  assert.deepEqual(Array.from(rows, r => r.minimumOrderStatus), ['不满足', '不满足', '不满足', '不满足', '不满足', '满足']);
  assert.deepEqual(Array.from(rows, r => r.sourceRows.length), [1, 1, 1, 1, 1, 1]);
  assert.deepEqual(Array.from(rows, r => r.oaMaterialCode), ['OA-A', 'OA-B', 'OA-A', 'OA-A', 'OA-A', 'OA-C']);
  context.rows = rows;
  for (const combined of [false, true]) {
    const { workbook } = run(`buildDetailWorkbook(rows, ${combined})`);
    const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
    const data = reopened.SheetNames.flatMap(name => XLSX.utils.sheet_to_json(reopened.Sheets[name], { header: 1, defval: '' }).slice(1));
    assert.deepEqual(data.map(r => [r[2], r[6], r[9]]), expected);
  }
  run('state.demandRows = rows; state.filters.set("businessUnit", new Set(["国内事业部"]))');
  assert.deepEqual(Array.from(run('getFilteredDemandRows()'), r => [r.businessUnit, r.quantityNumber]), [['国内事业部', 8], ['国内事业部', 0]]);
});

test('常规备货空白及占位OA逐行保留，编号内部符号不合并，两种导出总量守恒', async () => {
  const { context, run } = loadApp();
  context.records = {
    demand: allocationRecord([
      ['物料编码', '数量', '流程号'],
      ['A', 1, ''], ['A', 2, null], ['A', 3, '  '], ['A', 4, '/'], ['A', 5, '-'],
      ['A', 6, 'OA-A'], ['A', 7, 'OA A'], ['A', 8, 'OA/A'], ['A', 9, ' OA-A '],
      ['A', 10, '/'], ['A', 11, '-'],
    ]),
    purchaseDivision: allocationRecord([['物料编码', '采购下单人'], ['A', '李奇']], '产品线明细'),
  };
  const rows = await run('buildDemandAllocationRows(records)');
  assert.equal(rows.length, 10);
  const expected = [['', 1], ['', 2], ['', 3], ['/', 4], ['-', 5], ['OA-A', 15], ['OA A', 7], ['OA/A', 8], ['/', 10], ['-', 11]];
  assert.deepEqual(Array.from(rows, row => [row.oaProcessNo, row.quantityNumber]), expected);
  assert.deepEqual(Array.from(rows.slice(0, 5), row => row.sourceRows.length), [1, 1, 1, 1, 1]);
  assert.deepEqual(Array.from(rows[5].sourceRows, row => row.sourceRowNumber), [7, 10]);
  assert.equal(rows.reduce((sum, row) => sum + row.quantityNumber, 0), 66);
  context.rows = rows;
  for (const combined of [false, true]) {
    const { workbook } = run(`buildDetailWorkbook(rows, ${combined})`);
    const saved = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellNF: true });
    const details = saved.SheetNames.flatMap(name => {
      const sheet = saved.Sheets[name], [headers, ...data] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      const quantity = headers.indexOf('数量'), oa = headers.indexOf('OA备货流程号');
      for (let row = 1; row <= data.length; row++) {
        const cell = sheet[XLSX.utils.encode_cell({ r: row, c: quantity })];
        assert.equal(cell.t, 'n'); assert.equal(cell.z, '0');
      }
      return data.map(row => [row[oa], row[quantity]]);
    });
    assert.deepEqual(details, expected);
    assert.equal(details.reduce((sum, row) => sum + row[1], 0), 66);
  }
  context.records = { demand: allocationRecord([['物料编码', '数量'], ['A', 2], ['A', 3]]) };
  const missingOaColumn = await run('buildDemandAllocationRows(records)');
  assert.deepEqual(Array.from(missingOaColumn, row => [row.oaProcessNo, row.quantityNumber]), [['', 2], ['', 3]]);
});

test('常规备货同OA仍按事业部和物料区分，不同事业部或物料不合计', () => {
  const { context, run } = loadApp();
  context.rows = [
    { businessUnit: '国内事业部', materialCode: 'A', oaProcessNo: 'OA-1', quantityNumber: 1 },
    { businessUnit: '国内事业部', materialCode: 'A', oaProcessNo: 'OA-1', quantityNumber: 2 },
    { businessUnit: '海外事业一部', materialCode: 'A', oaProcessNo: 'OA-1', quantityNumber: 3 },
    { businessUnit: '国内事业部', materialCode: 'B', oaProcessNo: 'OA-1', quantityNumber: 4 },
  ];
  assert.deepEqual(Array.from(run('mergeDemandRowsByMaterial(rows)'), row => [row.businessUnit, row.materialCode, row.oaProcessNo, row.quantityNumber]), [
    ['国内事业部', 'A', 'OA-1', 3], ['海外事业一部', 'A', 'OA-1', 3], ['国内事业部', 'B', 'OA-1', 4],
  ]);
});

test('常规备货隔离不同OA不改变配件需求既有合并规则与导出格式', async () => {
  const { context, run } = loadApp();
  context.records = { demand: allocationRecord([['物料编码', '数量', '流程号'], ['A', 2.5, 'OA-1'], ['A', 3.75, 'OA-2']]) };
  const regular = await run('buildDemandAllocationRows(records, "regular")');
  const parts = await run('buildDemandAllocationRows(records, "parts")');
  assert.deepEqual(Array.from(regular, row => [row.oaProcessNo, row.quantityNumber]), [['OA-1', 2.5], ['OA-2', 3.75]]);
  assert.deepEqual(Array.from(parts, row => [row.oaProcessNo, row.quantityNumber]), [['OA-1/OA-2', 6.25]]);
  context.rows = parts;
  run('state.activeCategory = "parts"');
  const { workbook } = run('buildDetailWorkbook(rows)');
  const saved = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer', cellNF: true });
  const sheet = saved.Sheets[saved.SheetNames[0]];
  assert.equal(sheet.J2.v, 6.25); assert.equal(sheet.J2.z, '0');
});

test('常规和配件按要求货好时间拆行，同日不同写法合计，空白及异常日期不混入其他日期', () => {
  const { context, run } = loadApp();
  context.rows = [
    ['2026-12-01', 2], ['2026年12月1日', 3], ['2026/12/8', 7], ['', 0],
    ['-', NaN], ['/', 1.5], ['2026-02-30', 4], ['2027-12-01', 6],
  ].map(([requiredReadyDate, quantityNumber], i) => ({
    businessUnit: '事业部甲', materialCode: '0001', oaProcessNo: 'OA-1', buyer: '采购甲',
    requiredReadyDate, quantityNumber, minimumOrderQuantity: '6', sourceRowNumber: i + 2,
    sourceFile: '需求.xlsx', sourceSheet: '明细', supplierRemarks: `备注${i + 1}`,
  }));
  const before = JSON.stringify(context.rows);
  for (const category of ['regular', 'parts']) {
    context.category = category;
    const rows = run('mergeDemandRowsByMaterial(rows, category)');
    assert.deepEqual(Array.from(rows, r => r.requiredReadyDate), ['2026-12-01', '2026-12-08', '', '-', '/', '2026-02-30', '2027-12-01']);
    assert.deepEqual(Array.from(rows, r => r.quantityNumber), [5, 7, 0, NaN, 1.5, 4, 6]);
    assert.deepEqual(Array.from(rows, r => r.minimumOrderStatus), ['不满足', '满足', '不满足', '', '不满足', '不满足', '满足']);
    assert.deepEqual(Array.from(rows[0].sourceRows, r => r.sourceRowNumber), [2, 3]);
    assert.equal(rows[1].supplierRemarks, '备注3');
    context.output = rows;
    run('state.activeCategory = category');
    for (const combined of [false, true]) {
      const result = run(`buildDetailWorkbook(output, ${combined})`);
      const book = XLSX.read(XLSX.write(result.workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
      for (const sheet of Object.values(book.Sheets)) {
        const values = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        const dateCol = values[0].indexOf('要求货好时间'), qtyCol = values[0].indexOf('数量');
        assert(dateCol >= 0);
        assert.deepEqual(values.slice(1).map(r => r[dateCol]), Array.from(rows, r => r.requiredReadyDate));
        assert.deepEqual(values.slice(1).map(r => r[qtyCol]), [5, 7, 0, '', 1.5, 4, 6]);
        assert.equal(sheet[XLSX.utils.encode_cell({ r: 5, c: qtyCol })].z, '0');
        assert.equal((sheet['!merges'] || []).length, 0);
      }
    }
    assert.equal(JSON.stringify(context.rows), before);
  }
});

test('merge preserves blank codes and handles unknown, zero, signed decimal and overflowing quantities', () => {
  const { context, elements, run } = loadApp();
  const row = (materialCode, quantityNumber, oaProcessNo = 'OA-' + materialCode) => ({ materialCode, quantityNumber, oaProcessNo, minimumOrderQuantity: '1' });
  context.rows = [
    row('A', 2, 'OA1'), row('A', NaN, 'OA1'),
    row('B', 0, 'OA3'), row('B', 0, 'OA3'),
    row('C', -2), row('C', 2.5),
    row('', 1, 'OA4'), row(' ', 2, 'OA5'),
    row('D', Number.MAX_VALUE), row('D', Number.MAX_VALUE),
    row('E', NaN), row('E', NaN),
  ];
  const rows = run('mergeDemandRowsByMaterial(rows)');
  assert.equal(rows.length, 7);
  assert(Number.isNaN(rows[0].quantityNumber));
  assert.equal(rows[0].quantity, '');
  assert.equal(rows[0].minimumOrderStatus, '');
  assert.equal(rows[1].quantity, '0');
  assert.equal(rows[1].oaProcessNo, 'OA3');
  assert.equal(rows[2].quantity, '0.5');
  assert.equal(rows[2].minimumOrderStatus, '不满足');
  assert.equal(rows[3].oaProcessNo, 'OA4');
  assert.equal(rows[4].oaProcessNo, 'OA5');
  assert(Number.isNaN(rows[5].quantityNumber));
  assert(Number.isNaN(rows[6].quantityNumber));
  context.merged = rows;
  run('state.filteredRows = merged; updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '待核对');
});

test('duplicate quantity headers select demand detail, never SKU digits or transfer quantity', () => {
  const { context, run } = loadApp();
  context.headers = ['创建人', '数量', '品名', '数量', '要求货好时间', 'sku', '识别码'];
  context.row = ['测试申请人', 99, '测试产品', '7', '2026-09-25', 'YT02-WT-C', 'TEST-001'];
  assert.equal(run('findDemandQuantityColumnIndex(headers, { requiredReadyDate: 4 })'), 3);
  assert.equal(run('getDemandRowQuantity(row, { quantity: 3, materialCode: 6 })'), 7);
  assert.equal(run('findDemandQuantityColumnIndex(["识别码", "数量"], {})'), 1);
  assert.equal(run('findDemandQuantityColumnIndex(["数量", "数量", "识别码"], {})'), undefined);
  assert.equal(run('findDemandQuantityColumnIndex(["识别码", "sku"], {})'), undefined);
});

test('missing and invalid quantities never fall back; zero and valid signed decimals survive', () => {
  const { context, run } = loadApp();
  for (const [input, expected] of [[0, 0], ['0', 0], [' 7 ', 7], ['1,234.5', 1234.5], [-2, -2], ['+0.5', 0.5], [Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER]]) {
    context.input = input;
    assert.equal(run('getDemandRowQuantity([input, "YT02-WT-C", "2026-09-25"], { quantity: 0 })'), expected);
  }
  for (const input of ['', ' ', null, undefined, NaN, Infinity, 'YT02-WT-C', '2026-09-25', '7个', '1,2', '#N/A', 'Infinity']) {
    context.input = input;
    assert(Number.isNaN(run('getDemandRowQuantity([input, 7, "YT02-WT-C"], { quantity: 0 })')));
  }
  assert(Number.isNaN(run('getDemandRowQuantity([7, "YT02-WT-C"], {})')));
});

test('workbook import, rows, metrics, minimum-order comparison and export use detail quantities', async () => {
  const { context, elements, run } = loadApp();
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['创建人', '数量', '品名', '数量', '要求货好时间', 'sku', '识别码'],
    ['测试申请人', 99, '产品A', 7, '2026-09-25', 'YT02-WT-C', 'TEST-001'],
    ['测试申请人', 99, '产品B', 3, '2026-09-25', 'YT02-WT-PRO-C', 'TEST-002'],
    ['测试申请人', 99, '产品C', 0, '2026-09-25', 'SKU09', 'TEST-003'],
  ]), '需要备货');
  const bytes = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  context.records = { demand: { name: 'synthetic.xlsx', file: { name: 'synthetic.xlsx', arrayBuffer: async () => bytes } } };
  const rows = await run('buildDemandAllocationRows(records)');
  assert.deepEqual(Array.from(rows, row => row.quantityNumber), [7, 3, 0]);
  context.rows = rows;
  run('state.filteredRows = rows; updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '10');
  assert.equal(run('getMinimumOrderStatus(rows[0].quantityNumber, 5)'), '满足');
  assert.match(run('renderDemandTableRow(rows[0])'), /<td>7<\/td>/);
  let exported;
  context.window.XLSX.writeFile = (output) => { exported = output; };
  await run('downloadDetailWorkbook()');
  const output = XLSX.utils.sheet_to_json(exported.Sheets[exported.SheetNames[0]], { header: 1 });
  const index = output[0].indexOf('数量');
  assert.deepEqual(output.slice(1).map(row => row[index]), [7, 3, 0]);
  run('state.filteredRows = [{ quantityNumber: NaN }]; updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '待核对');
  assert.equal(elements.get('#quantityTotal').textContent, '数量合计：0（1 条数量待核对）');
  run('state.filteredRows = []; updateDemandMetrics()');
  assert.equal(elements.get('#beihuoTotal').textContent, '0');
});

test('采购分工只读取产品线明细，不混入整理或同名副本，缺表明确报错', async () => {
  const {context,run}=loadApp();
  const division=XLSX.utils.book_new();
  for(const [name,supplier] of [['整理','错误供应商'],['产品线明细','正确供应商'],['产品线明细旧版','旧供应商']]){
    XLSX.utils.book_append_sheet(division,XLSX.utils.aoa_to_sheet([['物料编码','供应商简称','采购下单人'],['TEST-ONLY',supplier,'采购员']]),name);
  }
  const demand=XLSX.utils.book_new();XLSX.utils.book_append_sheet(demand,XLSX.utils.aoa_to_sheet([['物料编码','数量','申请人'],['TEST-ONLY',5,'申请人']]),'需求');
  const record=wb=>({name:'测试.xlsx',file:{name:'测试.xlsx',arrayBuffer:async()=>XLSX.write(wb,{type:'buffer',bookType:'xlsx'})}});
  context.records={purchaseDivision:record(division),demand:record(demand)};
  const rows=await run('buildDemandAllocationRows(records)');assert.equal(rows[0].supplierShortName,'正确供应商');
  division.SheetNames=division.SheetNames.filter(n=>n!=='产品线明细');delete division.Sheets.产品线明细;
  context.records.purchaseDivision=record(division);
  await assert.rejects(run('buildDemandAllocationRows(records)'),/缺少“产品线明细”/);
});

test('供应商按中文名称排序，空值最后，同名稳定，导出与页面一致', async () => {
 const {context,run}=loadApp();
 context.rows=['中山','鸿诚','阿明','鸿诚','供应商10','供应商2',''].map((supplierShortName,i)=>({supplierShortName,materialCode:String(i),quantityNumber:i}));
 run('state.demandRows=rows; state.filteredRows=getFilteredDemandRows()');
 const sorted=run('state.filteredRows');assert.deepEqual(Array.from(sorted,r=>r.supplierShortName),['阿明','供应商2','供应商10','鸿诚','鸿诚','中山','']);
 assert.deepEqual(Array.from(sorted.filter(r=>r.supplierShortName==='鸿诚'),r=>r.materialCode),['1','3']);
 assert.equal(context.rows[0].supplierShortName,'中山');
 let book;context.window.XLSX.writeFile=w=>{book=w;};await run('downloadDetailWorkbook()');
 const data=XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1});
 assert.deepEqual(data.slice(1).map(r=>r[5]),Array.from(sorted,r=>r.supplierShortName));
 run('state.filters.get("supplierShortName").add("鸿诚")');assert.deepEqual(Array.from(run('getFilteredDemandRows()'),r=>r.materialCode),['1','3']);
});

test('需求表采购主体优先，手填只补空白，清空后恢复空白且不修改原始数据', async () => {
 const {context,run}=loadApp();context.rows=[{materialCode:'A',purchaseEntity:'原主体甲'},{materialCode:'B',purchaseEntity:''}];
 run('state.demandRows=rows;state.purchaseEntityOverride="手填主体";state.filteredRows=getFilteredDemandRows()');
 assert.deepEqual(Array.from(run('state.filteredRows'),r=>r.purchaseEntity),['原主体甲','手填主体']);
 let book;context.window.XLSX.writeFile=w=>{book=w;};await run('downloadDetailWorkbook()');
 const data=XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1});const col=data[0].indexOf('采购主体');assert.deepEqual(data.slice(1).map(r=>r[col]),['原主体甲','手填主体']);
 run('state.purchaseEntityOverride=""');assert.deepEqual(Array.from(run('getFilteredDemandRows()'),r=>r.purchaseEntity),['原主体甲','']);assert.equal(context.rows[0].purchaseEntity,'原主体甲');
});

test('采购主体按明确表头读取，兼容旧别名并保留合并后的来源主体', async () => {
 const {context,run}=loadApp();
 for (const header of ['采购主体','采购公司','采购组织']) {
  context.records={demand:allocationRecord([[header,'物料编码','数量','流程号'],[' 主体甲 ','A',1,'OA-1'],['主体乙','A',2,'OA-1'],['  ','B',0,'OA-2']])};
  const rows=await run('buildDemandAllocationRows(records)');
  context.rows=rows;run('state.demandRows=rows;state.purchaseEntityOverride="补充主体"');
  assert.deepEqual(Array.from(run('getFilteredDemandRows()'),r=>[r.purchaseEntity,r.quantityNumber]),[['主体甲、主体乙',3],['补充主体',0]]);
 }
 for (const reverse of [false,true]) {
  const rows=[['采购组织','物料编码','数量','采购主体'],['其他组织','A',1,'明细主体'],['其他组织','B',2,'']];
  context.records={demand:allocationRecord(rows.map(row=>reverse?[...row].reverse():row))};
  context.rows=await run('buildDemandAllocationRows(records)');
  run('state.demandRows=rows');
  assert.deepEqual(Array.from(run('getFilteredDemandRows()'),r=>r.purchaseEntity),['明细主体','补充主体']);
 }
});

test('下载文件名日期按北京时间计算，覆盖跨日跨月跨年及闰日',()=>{
 const {context,run}=loadApp();
 const calculate=date=>{context.now=new Date(date);return run('getBeijingToday(now)');};
 assert.equal(calculate('2026-10-14T15:59:00Z'),'2026-10-14');
 assert.equal(calculate('2026-10-14T16:01:00Z'),'2026-10-15');
 assert.equal(calculate('2026-10-31T16:00:00Z'),'2026-11-01');
 assert.equal(calculate('2026-12-31T16:00:00Z'),'2027-01-01');
 assert.equal(calculate('2028-02-28T16:00:00Z'),'2028-02-29');
});

test('手填交期备注保留，空白交期导出固定基准公式，不增加今天日期列',()=>{
 const {context,run}=loadApp();run('getBeijingToday=()=>"2026-12-01"');
 context.rows=[{buyer:'甲',quantityNumber:0,todayDate:'2026-10-15',deliveryDays:20,supplierDeliveryDate:'2026-11-04',supplierRemarks:'已确认'},{buyer:'乙',quantityNumber:1,todayDate:'2026-10-15',deliveryDays:7,supplierDeliveryDate:'',supplierRemarks:''}];
 const {workbook}=run('buildDetailWorkbook(rows)');
 const book=XLSX.read(XLSX.write(workbook,{type:'buffer',bookType:'xlsx'}),{type:'buffer',cellNF:true}),sheet=book.Sheets[book.SheetNames[0]];
 const headers=XLSX.utils.sheet_to_json(sheet,{header:1})[0];
 assert.equal(headers.includes('今天日期'),false);assert.equal(headers.includes('天数'),false);
 assert.equal(headers.indexOf('交付天数'),headers.indexOf('供应商反馈交期')-1);
 assert.equal(sheet.L2.v,20);assert.equal(sheet.L2.t,'n');assert.equal(sheet.L2.z,'0.00');
 assert.deepEqual(headers.slice(12,15),['供应商反馈交期','采购单订单号','供应商备注']);
 assert.equal(XLSX.SSF.format('yyyy-mm-dd',sheet.M2.v),'2026-11-04');assert.equal(sheet.M2.t,'n');assert.equal(XLSX.SSF.format('yyyy-mm-dd',sheet.M3.v),'2026-12-08');assert.equal(sheet.O2.v,'已确认');
 for(const [address,cell]of Object.entries(sheet))if(!address.startsWith('!')){if(address==='M3')assert.match(cell.f,/DATE\(2026,12,1\)\+L3/);else assert.equal(cell.f,undefined);}
});

test('常规备货手填交期和备注跟随来源行，筛选排序后不串行且无效日期阻止下载',async()=>{
 const {context,elements,run}=loadApp();
 context.records={
  demand:allocationRecord([['物料编码','数量'],['A',1],['B',2]],'需求'),
  purchaseDivision:allocationRecord([['物料编码','供应商简称','采购下单人'],['A','乙供应商','李奇'],['B','甲供应商','徐英']],'产品线明细'),
 };
 context.rows=await run('buildDemandAllocationRows(records)');
 run('state.demandRows=rows;renderDemandDashboard=()=>{}');
 context.firstId=run('getSupplierRowId(rows[0])');
 run('applySupplierEdit(firstId,"supplierDeliveryDate","2026年12月8日");applySupplierEdit(firstId,"supplierRemarks","先发一半")');
 run('state.filters.get("buyer").add("徐英")');
 assert.equal(run('getFilteredDemandRows().length'),1);
 run('state.filters.get("buyer").clear()');
 const sorted=run('getFilteredDemandRows()');
 assert.deepEqual(Array.from(sorted,row=>[row.materialCode,row.supplierDeliveryDate,row.supplierRemarks]),[['B','',''],['A','2026-12-08','先发一半']]);
 assert.equal(run('supplierValidationIssues().length'),0);
 run('applySupplierEdit(firstId,"supplierDeliveryDate","2026-02-30");state.filteredRows=getFilteredDemandRows();updateDemandMetrics()');
 assert.equal(run('supplierValidationIssues().length'),1);
 assert.equal(elements.get('#downloadDetailButton').disabled,true);
 run('applySupplierEdit(firstId,"supplierDeliveryDate","");state.filteredRows=getFilteredDemandRows();updateDemandMetrics()');
 assert.equal(run('supplierValidationIssues().length'),0);
 assert.equal(elements.get('#downloadDetailButton').disabled,false);
 assert.equal(run('state.demandRows[0].supplierRemarks'),'先发一半');
});


test('production cycle follows its exact header and preserves blank, zero and source text in both exports', async () => {
  const { context, run } = loadApp();
  const values = ['30天', 0, '', '/', 45];
  context.records = { demand: allocationRecord([['物料编码', '数量'], ...values.map((_, i) => [`00${i}`, 1])]) };
  for (const header of ['生产周期', '生产周期备注']) {
    const division = [['起订量', header, '物料编码', '采购下单人'], ...values.map((value, i) => [5, value, `00${i}`, i % 2 ? '徐英' : '李奇'])];
    context.records.purchaseDivision = allocationRecord(division, '产品线明细');
    context.rows = await run('buildDemandAllocationRows(records)');
    const expected = values.map(value => header === '生产周期' ? String(value) : '');
    assert.deepEqual(Array.from(context.rows, row => row.productionCycle), expected);
    for (const split of [false, true]) {
      const { workbook } = run(`buildDetailWorkbook(rows, ${split})`);
      const reopened = XLSX.read(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
      for (const sheet of Object.values(reopened.Sheets)) {
        const [headers, ...data] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        const cycle = headers.indexOf('生产周期');
        assert.equal(cycle, headers.indexOf('起订量') + 1);
        for (const row of data) assert.equal(row[cycle], expected[Number(row[headers.indexOf('正确物料编码')])]);
      }
    }
  }
});

test('起订量按表头识别，列移动、零值、空白及异常不会误判', () => {
 const {context,run}=loadApp();
 context.tables=[
  {source:{sheetName:'产品线明细'},rows:[
   ['起订量','供应商简称','物料编码'],
   [100,'甲','A'],[0,'甲','B'],['','甲','C'],['/','甲','D'],['无','甲','E'],['1,000','甲','F']
  ]},
  {source:{sheetName:'产品线明细备份'},rows:[['物料编码','起订量'],['A',1]]}
 ];
 const index=run('buildMinimumOrderIndex(tables).byMaterial');
 assert.equal(index.get('a'),100);assert.equal(index.get('b'),0);assert.equal(index.get('f'),1000);
 for(const code of ['c','d','e'])assert(!index.has(code));
 for(const [quantity,minimum,expected] of [[99,100,'不满足'],[100,100,'满足'],[101,100,'满足'],[0,100,'不满足'],[0,0,'满足'],[NaN,100,''],[100,NaN,'']]){
  context.quantity=quantity;context.minimum=minimum;
  assert.equal(run('getMinimumOrderStatus(quantity,minimum)'),expected);
 }
 context.tables=[{source:{sheetName:'产品线明细'},rows:[['物料编码','','','','','','','','','价格'],['A','','','','','','','','',100]]}];
 assert.equal(run('buildMinimumOrderIndex(tables).byMaterial.size'),0);
});

test('共享维度刷新合并或拆分明细时按来源保留手填交期和备注，冲突日期待核对', async () => {
  for (const [categoryId, demandSlotId] of [['regular', 'file-4'], ['parts', 'demand-parts']]) {
    const { context, elements, run } = loadApp();
    const applied = (record, id) => ({ ...record, id, applied: true });
    const division = merged => applied(allocationRecord([
      ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称'],
      ['001', '001', '李奇', '供应商甲'],
      ['002', merged ? '001' : '002', '李奇', '供应商甲'],
    ], '产品线明细'), 'file-2');
    context.categoryId = categoryId;
    context.sourceEntries = [
      ['file-1', applied(allocationRecord([
        ['物料编码', '', 'SKU', '物料名称'], ['001', '', 'SKU-1', '物料一'], ['002', '', 'SKU-2', '物料二'],
      ], '商品'), 'file-1')],
      ['file-2', division(false)],
      ['file-3', applied(allocationRecord([['姓名', '一级部门'], ['申请甲', '事业部甲']], '人员'), 'file-3')],
      [demandSlotId, applied(allocationRecord([['物料编码', '数量', '申请人', '流程号'], ['001', 2, '申请甲', 'OA-1'], ['002', 3, '申请甲', 'OA-1']], '需求'), demandSlotId)],
    ];
    run('state.activeCategory = categoryId; state.records = new Map(sourceEntries); renderDemandDashboard = () => {}');
    await run('refreshDemandDashboard()');
    assert.equal(run('state.demandRows.length'), 2, categoryId);
    run(`
      applySupplierEdit(getSupplierRowId(state.demandRows[0]), 'supplierDeliveryDate', '2026-12-15');
      applySupplierEdit(getSupplierRowId(state.demandRows[0]), 'supplierRemarks', '第一条手填');
      applySupplierEdit(getSupplierRowId(state.demandRows[1]), 'supplierRemarks', '第二条手填');
    `);
    const refreshDivision = async merged => {
      context.updatedDivision = division(merged);
      run('state.records.set("file-2", updatedDivision)');
      await run('refreshDemandDashboard({ preserveEdits: true })');
    };
    await refreshDivision(true);
    assert.equal(run('state.demandRows.length'), 1, categoryId);
    assert.equal(run('state.demandRows[0].supplierDeliveryDate'), '2026-12-15');
    assert.equal(run('state.demandRows[0].supplierRemarks'), '第一条手填\n第二条手填');
    assert.equal(run('supplierValidationIssues().length'), 0);
    await refreshDivision(false);
    assert.deepEqual(Array.from(run('state.demandRows'), row => [row.oaMaterialCode, row.supplierDeliveryDate, row.supplierRemarks]), [
      ['001', '2026-12-15', '第一条手填'], ['002', '', '第二条手填'],
    ], `${categoryId}: splitting must recover per-source values, not copy the merged value to every source`);
    run('applySupplierEdit(getSupplierRowId(state.demandRows[1]), "supplierDeliveryDate", "2026-12-20")');
    await refreshDivision(true);
    assert.equal(run('state.demandRows[0].supplierDeliveryDate'), '2026-12-15、2026-12-20');
    assert.equal(run('state.demandRows[0].supplierRemarks'), '第一条手填\n第二条手填');
    assert.equal(run('supplierValidationIssues().length'), 1);
    run('state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
    assert.equal(elements.get('#downloadDetailButton').disabled, true);
    assert.equal(elements.get('#downloadBuyerWorkbookButton').disabled, true);
    await refreshDivision(false);
    assert.deepEqual(Array.from(run('state.demandRows'), row => row.supplierDeliveryDate), ['2026-12-15', '2026-12-20']);
    assert.equal(run('supplierValidationIssues().length'), 0);
    run('state.filteredRows = getFilteredDemandRows(); updateDemandMetrics()');
    assert.equal(elements.get('#downloadDetailButton').disabled, false);
  }
});
