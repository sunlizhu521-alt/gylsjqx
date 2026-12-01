const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const X = require('../vendor/xlsx.full.min.js');

function storage() {
  const value = {};
  Object.defineProperties(value, {
    setItem: { value(key, text) { value[key] = text; }, writable: true },
    getItem: { value(key) { return value[key] ?? null; }, writable: true },
    removeItem: { value(key) { delete value[key]; } },
  });
  return value;
}
function loadApp(cache) {
  const elements = new Map();
  const document = { addEventListener() {}, querySelector(selector) {
    if (!elements.has(selector)) elements.set(selector, {
      events: {}, addEventListener(name, handler) { this.events[name] = handler; },
      querySelectorAll() { return []; }, setAttribute() {}, value: '',
    });
    return elements.get(selector);
  } };
  const context = vm.createContext({ console, document, window: { XLSX: X, localStorage: cache } });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../file-library.js'), 'utf8').replace(/\ninit\(\)\.catch\([\s\S]*$/, ''), context);
  const run = code => vm.runInContext(code, context);
  run('renderDemandDashboard=()=>{};state.dirty=false');
  return { run, context, elements };
}
function record(id, rows, sheet, uploadId = 'upload-1') {
  const b = X.utils.book_new(); X.utils.book_append_sheet(b, X.utils.aoa_to_sheet(rows), sheet);
  const bytes = X.write(b, { type: 'buffer', bookType: 'xlsx' });
  return { id, name: sheet + '.xlsx', uploadId, applied: true, file: { arrayBuffer: async () => bytes } };
}
function fixtures(category = 'electronic', uploadId = 'upload-1') {
  const id = { regular: 'file-4', b2b: 'demand-b2b', electronic: 'demand-electronic', parts: 'demand-parts' }[category];
  return [
    record('file-1', [['物料编码', '', 'SKU', '物料名称'], ['0001', '', 'SKU-1', '物料甲'], ['0002', '', 'SKU-2', '物料乙']], '商品'),
    record('file-2', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量', '生产周期'], ['0001', '0001', '采购甲', '供应商甲', 5, 30], ['0002', '0002', '采购乙', '供应商乙', 5, 30]], '产品线明细'),
    record('file-3', [['姓名', '一级部门'], ['申请人甲', '事业部甲']], '花名册'),
    record(id, [['物料编码', '物料名称', '数量', '申请人', '供应商备注'], ['0001', '甲', 1.2345, '申请人甲', '原备注'], ['0002', '乙', 0, '申请人甲', '']], '需求', uploadId),
  ];
}
async function start(app, records, category = 'electronic') {
  app.context.records = records; app.context.category = category;
  app.run('state.activeCategory=category;state.records=new Map(records.map(r=>[r.id,r]))');
  await app.run('refreshDemandDashboard({preserveEdits:true})');
}
function plain(value) { return JSON.parse(JSON.stringify(value)); }
function setToday(app, today) {
  app.run(`getBeijingToday = ((original) => (now) => now === undefined ? ${JSON.stringify(today)} : original(now))(getBeijingToday)`);
}

function deliveryFixtures(category, entries, savedAt = '2026-12-01T01:00:00Z', uploadId = 'upload-1') {
  const records = fixtures(category, uploadId);
  const codes = entries.map((_, i) => String(i + 1).padStart(4, '0'));
  records[0] = record('file-1', [['物料编码', '', 'SKU', '物料名称'], ...codes.map(code => [code, '', 'SKU-' + code, '物料' + code])], '商品');
  records[1] = record('file-2', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量', '生产周期'], ...codes.map(code => [code, code, '采购甲', '供应商甲', 5, 30])], '产品线明细');
  records[3] = record(records[3].id, [
    ['物料编码', '物料名称', '数量', '申请人', '交付天数', '供应商反馈交期'],
    ...entries.map((entry, i) => [codes[i], '物料' + codes[i], 1, '申请人甲', entry.days, entry.date ?? '']),
  ], '需求', uploadId);
  records[3].savedAt = savedAt;
  return records;
}

test('2B及电控填写逐格即时保存，刷新恢复空白、零值、精度及批量填写，不重复累计', async () => {
  for (const category of ['b2b', 'electronic']) {
    const cache = storage(), app = loadApp(cache), records = fixtures(category);
    await start(app, records, category);
    app.run('bindEvents()');
    const events = app.elements.get('#detailTableBody').events;
    // input alone must save, even if the page closes before blur/change.
    const input = { dataset: { b2bRow: app.run('state.demandRows[0].rowId'), b2bField: 'supplierRemarks' }, value: '保存的备注' };
    events.input({ type: 'input', target: { closest: selector => selector === '[data-b2b-field]' ? input : null } });
    app.run('applyB2bEdit(state.demandRows[0].rowId,"sku","");applyB2bEdit(state.demandRows[0].rowId,"quantity","0");applyB2bEdit(state.demandRows[1].rowId,"quantity","1.2345");applyB2bEdit(state.demandRows[1].rowId,"supplierDeliveryDate","2026-12-25")');
    app.run('state.b2bBulkValues={purchaseEntity:"批量主体",oaProcessNo:"OA-001"};applyB2bBulk(state.b2bBulkValues)');
    const restored = loadApp(cache); await start(restored, records, category);
    const rows = restored.run('state.demandRows');
    assert.equal(rows.length, 2); assert.equal(rows[0].supplierRemarks, '保存的备注'); assert.equal(rows[0].sku, '');
    assert.equal(rows[0].quantityNumber, 0); assert.equal(rows[1].quantityNumber, 1.2345);
    assert.equal(rows[1].supplierDeliveryDate, '2026-12-25'); assert.equal(rows[1].purchaseEntity, '批量主体');
    assert.equal(restored.run('state.b2bBulkValues.oaProcessNo'), 'OA-001');
    await restored.run('refreshDemandDashboard({preserveEdits:true})');
    assert.equal(restored.run('state.demandRows.length'), 2); assert.equal(restored.run('state.demandRows[1].quantityNumber'), 1.2345);
  }
});

test('常规及配件交期备注、采购主体恢复，维度合并及拆分按原始来源恢复填写', async () => {
  for (const category of ['regular', 'parts']) {
    const cache = storage(), app = loadApp(cache), records = fixtures(category);
    await start(app, records, category);
    app.run('applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","");applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierDeliveryDate","2026-12-20");applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierRemarks","第二条备注");state.purchaseEntityOverride="手填主体";saveCurrentDraft()');
    const restored = loadApp(cache); await start(restored, records, category);
    assert.equal(restored.run('state.purchaseEntityOverride'), '手填主体');
    assert.deepEqual(plain(restored.run('state.demandRows.map(r=>[r.supplierRemarks,r.supplierDeliveryDate||""])')), [['', '2026-12-20'], ['第二条备注', '']]);
    const merged = [...records]; merged[1] = record('file-2', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称'], ['0001', '0001', '采购甲', '供应商甲'], ['0002', '0001', '采购甲', '供应商甲']], '产品线明细');
    await start(restored, merged, category); assert.equal(restored.run('state.demandRows.length'), 1);
    restored.run('saveCurrentDraft()');
    const split = loadApp(cache); await start(split, records, category);
    assert.deepEqual(plain(split.run('state.demandRows.map(r=>[r.supplierRemarks,r.supplierDeliveryDate||""])')), [['', '2026-12-20'], ['第二条备注', '']]);
  }
});

test('同名需求重新上传不套用旧填写，旧页面写入不覆盖新上传，类别缓存隔离', async () => {
  const cache = storage(), old = loadApp(cache), current = loadApp(cache);
  await start(old, fixtures()); old.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","旧填写")');
  await start(current, fixtures('electronic', 'upload-2'));
  assert.equal(current.run('state.demandRows[0].supplierRemarks'), '原备注');
  current.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","新填写")');
  old.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","旧窗口迟到的填写")');
  const reopened = loadApp(cache); await start(reopened, fixtures('electronic', 'upload-2'));
  assert.equal(reopened.run('state.demandRows[0].supplierRemarks'), '新填写');
  const b2b = loadApp(cache); await start(b2b, fixtures('b2b'), 'b2b');
  assert.equal(b2b.run('state.demandRows[0].supplierRemarks'), '原备注');
  b2b.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","2B填写")');
  reopened.run('clearCategoryDrafts("electronic")');
  assert.equal(Object.keys(cache).length, 1); assert(Object.keys(cache)[0].includes(':b2b:'));
  b2b.run('clearCategoryDrafts()'); assert.equal(Object.keys(cache).length, 0);
});

test('旧上传文件无uploadId也能恢复；读取或保存失败明确提示，不丢当前填写', async () => {
  const cache = storage(), app = loadApp(cache), records = fixtures();
  delete records[3].uploadId; Object.assign(records[3], { size: 123, savedAt: '2026-11-30T10:00:00Z' });
  await start(app, records); app.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","已有填写")');
  const reopened = loadApp(cache); await start(reopened, records); assert.equal(reopened.run('state.demandRows[0].supplierRemarks'), '已有填写');
  cache.setItem = () => { throw new Error('QuotaExceededError'); };
  reopened.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","内存填写")');
  assert.equal(reopened.run('state.demandRows[0].supplierRemarks'), '内存填写');
  assert.match(reopened.run('state.draftStatus'), /保存失败.*下载备份/);
  cache[Object.keys(cache)[0]] = '{broken';
  const broken = loadApp(cache); await start(broken, records);
  assert.equal(broken.run('state.demandRows.length'), 2); assert.match(broken.run('state.draftStatus'), /读取失败/);
});

test('文件简称提取型号、允许修改并随类别保存，重新上传恢复新文件默认名称', async () => {
  const cache = storage(), app = loadApp(cache), records = fixtures();
  records[3].name = 'AX10手控器备货物料.xlsx';
  await start(app, records);
  assert.equal(app.run('state.filenameShortName'), 'AX10');
  for (const [name, result] of [['AX10手控器备货物料.xlsx', 'AX10'], ['Z57-PJ配件.xls', 'Z57-PJ'], ['西班牙订单SKU详情-284件.xlsx', '西班牙订单SKU详情-284件'], ['2026年需求.xlsx', '2026年需求']]) {
    app.context.name = name; assert.equal(app.run('defaultAllocationName(name)'), result);
  }
  app.run('bindEvents()');
  const input = app.elements.get('#filenameShortNameInput'); input.value = 'AX10二批'; input.events.input();
  const restored = loadApp(cache); await start(restored, records);
  assert.equal(restored.run('state.filenameShortName'), 'AX10二批');
  assert.equal(restored.run('allocationFileName([{applicant:"甲"},{applicant:"乙"},{applicant:"甲"}],"电控部门订单","2026-12-01",state.filenameShortName)'), '2026-12-01-AX10二批-电控部门订单+甲&乙');
  const replaced = loadApp(cache), next = fixtures('electronic', 'upload-2'); next[3].name = 'AX11备货.xlsx';
  await start(replaced, next); assert.equal(replaced.run('state.filenameShortName'), 'AX11');
});

test('交付天数按填写当天计算，覆盖跨月跨年闰年零值和非法天数', () => {
  const app = loadApp(storage());
  for (const [days, today, expected] of [[0,'2026-12-01','2026-12-01'],[30,'2026-12-01','2026-12-31'],[1,'2026-12-31','2027-01-01'],[1,'2028-02-28','2028-02-29'],[1,'2026-02-28','2026-03-01'],['','2026-12-01',''],[-1,'2026-12-01',''],['1.5','2026-12-01',''],['abc','2026-12-01',''],[1,'2026-02-30',''],[999999999,'2026-12-01','']]) {
    Object.assign(app.context, {days,today}); assert.equal(app.run('calculateSupplierDeliveryDate(days,today)'), expected);
  }
});

test('四类交付天数和生成交期保存后不随日期顺延，手选日期保留，导出整数格式', async () => {
  for (const category of ['regular','parts','b2b','electronic']) {
    const cache=storage(), app=loadApp(cache), records=fixtures(category);
    await start(app, records, category);
    app.run('getBeijingToday=()=>"2026-12-01"');
    const apply = (key, value) => {
      Object.assign(app.context,{editKey:key,editValue:value});
      app.run('usesRowEditor()?applyB2bEdit(state.demandRows[0].rowId,editKey,editValue):applySupplierEdit(getSupplierRowId(state.demandRows[0]),editKey,editValue)');
    };
    app.run('bindEvents()');
    const editor = ['b2b','electronic'].includes(category), dateInput = { value: '' };
    const dayInput = { value:'7', dataset:editor ? { b2bField:'deliveryDays',b2bRow:app.run('state.demandRows[0].rowId') } : {supplierField:'deliveryDays',supplierRow:app.run('getSupplierRowId(state.demandRows[0])')} };
    dayInput.closest = selector => selector==='tr' ? {querySelector:()=>dateInput} : selector===(editor?'[data-b2b-field]':'[data-supplier-field]') ? dayInput : null;
    app.elements.get('#detailTableBody').events.input({type:'input',target:dayInput});
    assert.equal(dateInput.value,'2026-12-08');
    assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'),'2026-12-08');
    const next=loadApp(cache); next.run('getBeijingToday=()=>"2026-12-05"'); await start(next,records,category);
    assert.equal(next.run('state.demandRows[0].deliveryDays'),'7');
    assert.equal(next.run('state.demandRows[0].supplierDeliveryDate'),'2026-12-08');
    apply('supplierDeliveryDate','2026-12-18');
    apply('deliveryDays',''); assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'),'2026-12-18');
    apply('deliveryDays','0'); assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'),'2026-12-01');
    apply('deliveryDays','-2'); assert.equal(app.run('supplierValidationIssues()[0].field'),'deliveryDays');
    assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'),'2026-12-01');
    apply('deliveryDays','0');
    const result=app.run('buildDetailWorkbook(state.demandRows,true,usesRowEditor()?getEditorColumns():COMBINED_EXPORT_COLUMNS)');
    const b=X.read(X.write(result.workbook,{type:'buffer',bookType:'xlsx'}),{cellNF:true});
    for(const sheet of Object.values(b.Sheets)) {
      const header=X.utils.sheet_to_json(sheet,{header:1})[0];
      const cell=sheet[X.utils.encode_cell({r:1,c:header.indexOf('交付天数')})];
      const material=sheet[X.utils.encode_cell({r:1,c:header.indexOf('正确物料编码')})];
      if(material.v==='0001') { assert.equal(cell.v,0); assert.equal(cell.t,'n'); assert.equal(cell.z,'0'); }
      else assert.equal(cell.v,'');
      const quantity=sheet[X.utils.encode_cell({r:1,c:header.indexOf('数量')})];
      assert.equal(quantity.z,'0');
    }
  }
});

for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
  test(`${category}：上传已有交付天数自动补算空白交期，保留已有交期，预览与导出一致`, async () => {
    const app = loadApp(storage()), records = deliveryFixtures(category, [
      { days: 7 }, { days: 0 }, { days: '' }, { days: '异常' },
      { days: 7, date: '2026年12月20日' }, { days: 7, date: '待供应商确认' },
    ]);
    setToday(app, '2026-12-09');
    await start(app, records, category);
    const dates = plain(app.run('state.demandRows.map(row=>row.supplierDeliveryDate)'));
    assert.deepEqual(dates, ['2026-12-08', '2026-12-01', '', '', '2026-12-20', '待供应商确认']);
    assert.deepEqual(plain(app.run('supplierValidationIssues().map(issue=>issue.field)')), ['deliveryDays', 'supplierDeliveryDate']);
    // Export only valid rows, as the UI correctly blocks the two invalid source values.
    const result = app.run('buildDetailWorkbook(state.demandRows.filter((row,i)=>![3,5].includes(i)),true,usesRowEditor()?getEditorColumns():COMBINED_EXPORT_COLUMNS)');
    const exported = X.read(X.write(result.workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
    for (const sheet of Object.values(exported.Sheets)) {
      const header = X.utils.sheet_to_json(sheet, { header: 1 })[0], column = header.indexOf('供应商反馈交期');
      for (const [r, expected] of ['2026-12-08', '2026-12-01', '', '2026-12-20'].entries()) {
        const cell = sheet[X.utils.encode_cell({ r: r + 1, c: column })];
        assert.equal(cell?.v ?? '', expected);
        assert.equal(cell?.f, undefined);
        if (expected) { assert.equal(cell.t, 's'); assert.equal(cell.z, '@'); }
      }
    }
  });

  test(`${category}：上传自动交期按原上传日固定，次日恢复及人工清空和改日期不被覆盖`, async () => {
    const cache = storage(), records = deliveryFixtures(category, [{ days: 7 }, { days: 0 }]);
    const first = loadApp(cache); setToday(first, '2026-12-01');
    await start(first, records, category);
    assert.equal(first.run('state.demandRows[0].supplierDeliveryDate'), '2026-12-08');
    const next = loadApp(cache); setToday(next, '2026-12-02');
    await start(next, records, category);
    assert.deepEqual(plain(next.run('state.demandRows.map(row=>row.supplierDeliveryDate)')), ['2026-12-08', '2026-12-01']);
    next.run('usesRowEditor()?applyB2bEdit(state.demandRows[0].rowId,"supplierDeliveryDate",""):applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierDeliveryDate","")');
    next.run('usesRowEditor()?applyB2bEdit(state.demandRows[1].rowId,"supplierDeliveryDate","2026-12-25"):applySupplierEdit(getSupplierRowId(state.demandRows[1]),"supplierDeliveryDate","2026-12-25")');
    const restored = loadApp(cache); setToday(restored, '2026-12-03');
    await start(restored, records, category);
    await restored.run('refreshDemandDashboard({preserveEdits:true})');
    assert.deepEqual(plain(restored.run('state.demandRows.map(row=>row.supplierDeliveryDate)')), ['', '2026-12-25']);
    const replaced = loadApp(cache), newRecords = deliveryFixtures(category, [{ days: 7 }, { days: 0 }], '2026-12-02T01:00:00Z', 'upload-2');
    setToday(replaced, '2026-12-03');
    await start(replaced, newRecords, category);
    assert.equal(newRecords[3].name, records[3].name);
    assert.deepEqual(plain(replaced.run('state.demandRows.map(row=>row.supplierDeliveryDate)')), ['2026-12-09', '2026-12-02']);
  });
}

test('上传时间以北京时间跨日取基准，不用 UTC 日期或恢复当天', async () => {
  for (const [savedAt, expected] of [['2026-12-31T15:59:59Z', '2026-12-31'], ['2026-12-31T16:00:00Z', '2027-01-01']]) {
    const app = loadApp(storage()); setToday(app, '2027-01-10');
    await start(app, deliveryFixtures('electronic', [{ days: 0 }], savedAt), 'electronic');
    assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'), expected);
  }
});

test('常规合并不同自动交期时保留冲突并阻止下载，拆分恢复各源交期', async () => {
  const app = loadApp(storage()), records = deliveryFixtures('regular', [{ days: 7 }, { days: 9 }]);
  const merged = [...records];
  merged[1] = record('file-2', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称'], ['0001', '0001', '采购甲', '供应商甲'], ['0002', '0001', '采购甲', '供应商甲']], '产品线明细');
  await start(app, merged, 'regular');
  assert.equal(app.run('state.demandRows.length'), 1);
  assert.equal(app.run('state.demandRows[0].supplierDeliveryDate'), '2026-12-08、2026-12-10');
  assert(app.run('allocationValidationIssues().some(issue=>issue.field==="supplierDeliveryDate")'));
  await start(app, records, 'regular');
  assert.deepEqual(plain(app.run('state.demandRows.map(row=>row.supplierDeliveryDate)')), ['2026-12-08', '2026-12-10']);
});
