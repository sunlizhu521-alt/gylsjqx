const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const X = require('../../vendor/xlsx.full.min.js');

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

function supplierFixtures(category) {
  const records = fixtures(category);
  records[0] = record('file-1', [['物料编码', '销售系列', '采购组'], ['0001', '系列一', '甲组'], ['0002', '系列二', '乙组']], '商品');
  records[1] = record('file-2', [
    ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商', '供应商简称', '起订量', '生产周期', '采购组'],
    ['0001', '0001', '采购甲', '甲有限公司', '甲', 0, 30, '甲组'],
    ['0001', '0001', '采购乙', '乙有限公司', '乙', 8, 40, '乙组'],
    ['0001', '0001', '采购乙', '乙有限公司', '乙', 8, 40, '乙组'],
    ['0099', '0001', '采购丙', '丙有限公司', '不应混入', 5, 10, '乙组'],
    ['0002', '0002', '采购丁', '丙有限公司、丁有限公司', '丙、丁', 1, 20, '乙组'],
  ], '产品线明细');
  records[3] = record(records[3].id, [['物料编码', '数量', '流程号', '采购主体'], ['0001', 6, 'OA-1', '原主体'], ['0002', 0, 'OA-2', '原主体']], '需求');
  records.push(record('file-5', [['供应商名称', '系列'], ['甲有限公司', '系列一'], ['丁有限公司', '系列二']], '新加坡'));
  return records;
}

test('四类备货多家供应商必须单选，按简称去重，联动分工和新加坡，正式下载与预览一致', async () => {
  for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
    const cache = storage(), app = loadApp(cache), records = supplierFixtures(category);
    app.context.window.JSZip = {};
    await start(app, records, category);
    const select = (index, name) => {
      app.context.target = app.run(`state.demandRows[${index}]`);
      app.context.name = name;
      app.run('applySupplierChoice(target.rowId || getSupplierRowId(target), name)');
    };
    const checkButtons = pending => {
      app.run('state.filteredRows=getFilteredDemandRows(); updateDemandMetrics()');
      for (const id of ['#downloadDetailButton', '#downloadBuyerWorkbookButton']) assert.equal(app.elements.get(id).disabled, pending);
      assert.equal(app.elements.get('#downloadReviewButton').disabled, !pending);
    };
    assert.deepEqual(plain(app.run('state.demandRows.map(r=>r.supplierOptions)')), [['甲', '乙'], ['丙', '丁']]);
    assert.match(app.run('renderDemandTableRow(state.demandRows[0])'), /data-supplier-choice=.*请选择供应商/);
    assert.deepEqual(plain(app.run('state.filterOptions.supplierShortName')), ['待选供应商']);
    select(0, '无此供应商');
    assert.equal(app.run('getReviewRows().length'), 2);
    checkButtons(true);
    select(0, '甲');
    const first = () => plain(app.run('state.demandRows.map(r=>[r.supplierShortName,r.buyer,r.minimumOrderQuantity,r.productionCycle,r.minimumOrderStatus,r.singaporeOrder,r.purchaseEntity])[0]'));
    assert.deepEqual(first(), ['甲', '采购甲', '0', '30', '满足', '是', 'VOCIC INTERNATIONAL TECHNOLOGY PTE. LTD.']);
    checkButtons(true);
    select(0, '乙');
    assert.deepEqual(first(), ['乙', '采购乙', '8', '40', '不满足', '否', '原主体']);
    select(1, '丁');
    assert.equal(app.run('state.demandRows[1].singaporeOrder'), '是');
    checkButtons(false);
    assert.match(app.run('renderDemandTableRow(state.demandRows[0])'), /value="乙" selected/);
    for (const combined of [false, true]) {
      const { workbook } = app.run(`buildDetailWorkbook(getFilteredDemandRows(), ${combined}, usesRowEditor() ? getEditorColumns() : undefined)`);
      const book = X.read(X.write(workbook, { type: 'buffer', bookType: 'xlsx' }), { type: 'buffer' });
      const [header, ...body] = X.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1 });
      assert.deepEqual(body.map(r => [r[header.indexOf('供应商简称')], r[header.indexOf('数量')]]), [['丁', 0], ['乙', 6]]);
    }
    const restored = loadApp(cache);
    await start(restored, records, category);
    assert.deepEqual(plain(restored.run('state.demandRows.map(r=>r.supplierShortName)')), ['乙', '丁']);
    records[1] = { ...records[1], uploadId: 'new-division' };
    await start(restored, records, category);
    assert.equal(restored.run('state.demandRows.filter(supplierPending).length'), 2);
    select(0, '');
    checkButtons(true);
  }
});

test('常规与配件合并行按来源保存供应商，手填交期备注保留，重传需求不沿用', async () => {
  for (const category of ['regular', 'parts']) {
    const cache = storage(), app = loadApp(cache), records = supplierFixtures(category);
    records[3] = record(records[3].id, [['物料编码', '数量', '流程号'], ['0001', 6, 'OA-1'], ['0001', 2, 'OA-1']], '需求');
    await start(app, records, category);
    app.run('const id = getSupplierRowId(state.demandRows[0]); applySupplierEdit(id, "supplierRemarks", "保留"); applySupplierChoice(id, "乙"); applySupplierEdit(id, "supplierDeliveryDate", "2026-12-31")');
    const restored = loadApp(cache);
    await start(restored, records, category);
    assert.deepEqual(plain(restored.run('state.demandRows.map(r=>[r.supplierShortName,r.quantityNumber,r.minimumOrderStatus,r.supplierRemarks,r.supplierDeliveryDate])')), [['乙', 8, '满足', '保留', '2026-12-31']]);
    records[3] = { ...records[3], uploadId: 'new-demand' };
    const replaced = loadApp(cache);
    await start(replaced, records, category);
    assert.equal(replaced.run('state.demandRows.filter(supplierPending).length'), 1);
  }
});

test('2B和电控已有有效手填简称可保留，换编码须重新选择，切换场景草稿互不影响', async () => {
  const app = loadApp(storage()), records = supplierFixtures('b2b');
  records.push(supplierFixtures('electronic')[3]);
  await start(app, records, 'b2b');
  app.run('renderShell=()=>{}; const row=state.demandRows[0]; row.overrides.supplierShortName="甲"; refreshB2bRow(row)');
  assert.equal(app.run('row.supplierShortName'), '甲');
  app.run('applyB2bEdit(row.rowId,"materialCode","0002")');
  assert.equal(app.run('supplierPending(row)'), true);
  app.run('applySupplierChoice(row.rowId,"丙")');
  await app.run('switchCategory("electronic")');
  assert.equal(app.run('state.demandRows.filter(supplierPending).length'), 2);
  app.run('applySupplierChoice(state.demandRows[0].rowId,"乙")');
  await app.run('switchCategory("b2b")');
  assert.equal(app.run('state.demandRows[0].supplierShortName'), '丙');
  await app.run('switchCategory("electronic")');
  assert.equal(app.run('state.demandRows[0].supplierShortName'), '乙');
});

test('2B和电控的新加坡主体优先于默认、手填和批量值，切换物料或移除名录时恢复草稿', async () => {
  const company = 'VOCIC INTERNATIONAL TECHNOLOGY PTE. LTD.';
  for (const category of ['b2b', 'electronic']) {
    const cache = storage(), app = loadApp(cache), records = fixtures(category);
    records[0] = record('file-1', [['物料编码', '销售系列'], ['0001', '系列一'], ['0002', '系列二']], '商品');
    await start(app, records, category);
    app.run('applyB2bEdit(state.demandRows[0].rowId, "purchaseEntity", "原手填主体")');
    const directory = record('file-5', [['供应商名称', '系列'], ['供应商甲', '系列一']], '新加坡');
    await start(app, [...records, directory], category);
    const first = () => app.run('state.demandRows[0]');
    assert.equal(first().purchaseEntity, company);
    assert.equal(first().overrides.purchaseEntity, '原手填主体');
    assert.doesNotMatch(app.run('renderDemandTableRow(state.demandRows[0])'), /data-b2b-field="purchaseEntity"/);
    app.run('applyB2bBulk({purchaseEntity:"批量主体"}); applyB2bEdit(state.demandRows[0].rowId, "purchaseEntity", "再次手填")');
    assert.equal(first().purchaseEntity, company);
    assert.equal(app.run('state.demandRows[1].purchaseEntity'), '批量主体');
    app.run('applyB2bEdit(state.demandRows[0].rowId, "materialCode", "0002")');
    assert.equal(first().purchaseEntity, '原手填主体');
    app.run('applyB2bEdit(state.demandRows[0].rowId, "materialCode", "0001")');
    assert.equal(first().purchaseEntity, company);
    app.run('applyB2bEdit(state.demandRows[0].rowId, "supplierShortName", "供应商乙")');
    assert.equal(first().purchaseEntity, '原手填主体');
    app.run('applyB2bEdit(state.demandRows[0].rowId, "supplierShortName", "供应商甲")');
    const restored = loadApp(cache);
    await start(restored, [...records, directory], category);
    assert.equal(restored.run('state.demandRows[0].purchaseEntity'), company);
    await start(restored, records, category);
    assert.equal(restored.run('state.demandRows[0].purchaseEntity'), '原手填主体');
  }
});

function channelFixtures(category) {
  const records = fixtures(category);
  records[2] = record('file-3', [['姓名', '一级部门'], ['甲', '海外事业一部'], ['乙', '海外事业一部'], ['丙', '海外事业一部'], ['丁', '国内事业部']], '花名册');
  records[3] = record(records[3].id, [['物料编码', '数量', '申请人', '流程号', '事业部'],
    ['0001', 1, '甲', 'OA-1', '来源旧部门'], ['0001', 2, '乙', 'OA-1', '来源旧部门'],
    ['0001', 3, '乙', 'OA-1', '来源旧部门'], ['0001', 4, '丁', 'OA-1', '来源旧部门'],
    ['0002', 0, '丙', 'OA-1', '来源旧部门'],
  ], '需求');
  records.push(record('sales-channels', [['运营', '销售分渠道', '事业部'],
    ['甲', '英国组', '海外事业一部'], ['甲', '不应取值', '国内事业部'],
    ['乙', '欧盟组', '海外事业一部'], ['乙', '美洲部', '海外事业一部'], ['乙', '欧盟组', '海外事业一部'],
  ], '渠道'));
  return records;
}

test('四类共用销售渠道，唯一自动匹配，冲突分行确认并恢复；替换表不套用旧渠道选择', async () => {
  for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
    const cache = storage(), app = loadApp(cache), records = channelFixtures(category);
    await start(app, records, category);
    assert.equal(app.run('state.demandRows.length'), 5, 'unresolved source rows cannot be merged');
    assert.deepEqual(plain(app.run('state.demandRows.map(r=>r.businessUnit)')), ['英国组', '海外事业一部', '海外事业一部', '国内事业部', '海外事业一部']);
    assert.equal(app.run('state.demandRows.filter(r=>r.channelIssue).length'), 3);
    if (['b2b', 'electronic'].includes(category)) {
      app.run('applyB2bEdit(state.demandRows[0].rowId,"businessUnit","")');
      assert.equal(app.run('state.demandRows[0].businessUnit'), '');
      assert(app.run('state.demandRows[0].channelIssue'));
      await app.run('applyChannelChoice(state.demandRows[0].rowId,"英国组")');
    }
    for (const [index, value] of [[1, '欧盟组'], [2, '美洲部'], [4, '补录渠道']]) {
      app.context.index = index; app.context.value = value;
      await app.run('applyChannelChoice(state.demandRows[index].rowId || getSupplierRowId(state.demandRows[index]), value, index !== 4)');
    }
    app.run('usesRowEditor() ? applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","保留备注") : applySupplierEdit(getSupplierRowId(state.demandRows[0]),"supplierRemarks","保留备注")');
    const restored = loadApp(cache); await start(restored, records, category);
    assert.deepEqual(plain(restored.run('state.demandRows.map(r=>[r.businessUnit,r.quantityNumber])')), [['英国组',1],['欧盟组',2],['美洲部',3],['国内事业部',4],['补录渠道',0]]);
    assert.equal(restored.run('state.demandRows.filter(r=>r.channelIssue).length'), 0);
    const changed = [...records]; changed[4] = { ...changed[4], uploadId: 'new-channel-upload' };
    await start(restored, changed, category);
    assert.equal(restored.run('state.demandRows.filter(r=>r.channelIssue).length'), 3);
    assert.equal(restored.run('state.demandRows[0].supplierRemarks'), '保留备注');
    await start(restored, changed.slice(0, 4), category);
    assert(restored.run('state.demandRows.every(r=>!r.channelContext && !r.channelIssue)'));
    assert(restored.run('state.demandRows.every(r=>["海外事业一部","国内事业部"].includes(r.businessUnit))'));
    assert.equal(restored.run('state.demandRows.reduce((n,r)=>n+r.quantityNumber,0)'), 10);
  }
});

test('常规和配件按确认后的渠道合计，重新上传渠道表后恢复原始待核对行', async () => {
  for (const category of ['regular', 'parts']) {
    const app = loadApp(storage()), records = channelFixtures(category);
    await start(app, records, category);
    for (let i = 0; i < 2; i++) await app.run('applyChannelChoice(getSupplierRowId(state.demandRows.find(r=>r.applicant==="乙" && r.channelIssue)), "欧盟组")');
    assert.equal(app.run('state.demandRows.length'), 4);
    assert.equal(app.run('state.demandRows.find(r=>r.businessUnit==="欧盟组").quantityNumber'), 5);
    const changed = [...records]; changed[4] = { ...changed[4], uploadId: 'replacement' };
    await start(app, changed, category);
    assert.equal(app.run('state.demandRows.length'), 5);
    assert.equal(app.run('state.demandRows.filter(r=>r.applicant==="乙" && r.channelIssue).length'), 2);
  }
});

test('DME BU 与全球招商事业部视为同一渠道，原渠道表的人工选择仍可恢复', () => {
  const app = loadApp(storage());
  app.context.tables = [{ rows: [['事业部','销售分渠道','运营'],
    ['海外事业一部','DME BU','甲'],['海外事业一部','全球招商事业部','甲'],
    ['海外事业一部','DME BU','乙'],['海外事业一部','欧盟组','乙']] }];
  app.run('channels=buildSalesChannelIndex(tables,{uploadId:"原文件"})');
  const auto = app.run('resolveSalesChannel("甲","海外事业一部",channels)');
  assert.deepEqual(plain(auto.channelCandidates), ['全球招商事业部']);
  assert.equal(auto.businessUnit, '全球招商事业部');
  app.context.choice = { context: app.run('JSON.stringify(["乙","海外事业一部","原文件",uniqueSortedValues(["DME BU","欧盟组"]),false])'), value:'欧盟组' };
  const selected = () => app.run('resolveSalesChannel("乙","海外事业一部",channels,choice)');
  assert.equal(selected().businessUnit, '欧盟组');
  app.context.choice.value = 'DME BU';
  assert.equal(selected().businessUnit, '全球招商事业部');
  app.run('channels.identity="替换文件"');
  assert.ok(selected().channelIssue);
});

test('渠道表校验表头，重复同值去重，空白及错误值不得作为唯一渠道', () => {
  const app = loadApp(storage());
  assert.throws(()=>app.run('buildSalesChannelIndex([{rows:[["姓名","部门"]]}])'), /找不到表头/);
  assert.throws(()=>app.run('buildSalesChannelIndex([{rows:[["事业部","销售分渠道","运营","运营"]]}])'), /重复表头/);
  app.context.tables = [{ rows: [['事业部','销售分渠道','运营'],['海外事业一部','欧盟组','甲'],['海外事业一部','欧盟组','甲'],['海外事业一部','','甲'],['海外事业一部','#N/A','乙'],['海外事业一部','海外事业一部','丙']] }];
  app.run('channels=buildSalesChannelIndex(tables)');
  assert.deepEqual(plain(app.run('channels.byName.get("甲").values')), ['欧盟组']);
  for (const name of ['甲', '乙', '丙']) { app.context.name = name; assert(app.run('resolveSalesChannel(name,"海外事业一部",channels).channelIssue')); }
  assert.equal(app.run('resolveSalesChannel("甲","国内事业部",channels).businessUnit'), '国内事业部');
});

test('电控再次批量填充跨页更新，保留原值、人工编辑和采购订单号，刷新后仍可更新', async () => {
  const cache = storage(), app = loadApp(cache), records = fixtures();
  records[3] = record('demand-electronic', [
    ['物料编码','数量','采购主体','采购订单号','供应商备注'],
    ...Array.from({length:22}, (_,i)=>['0001',i+1,i===0?'主体甲':'','000'+i,'备注'+i]),
  ], '需求');
  await start(app, records);
  const initial = {businessUnit:'部门甲',applicant:'经办甲',purchaseEntity:'主体甲',oaProcessNo:'OA-A',requiredReadyDate:'2026/12/20'};
  app.context.initial = initial;
  app.run('state.b2bBulkValues=initial;applyB2bBulk(initial)');
  app.run('applyB2bEdit(state.demandRows[1].rowId,"purchaseEntity","主体丙");applyB2bEdit(state.demandRows[2].rowId,"oaProcessNo","人工编号")');
  app.run('state.b2bBulkValues.purchaseEntity="主体乙";saveCurrentDraft()');
  const reopened=loadApp(cache);await start(reopened,records);
  const rows=reopened.run('state.demandRows');
  assert.equal(rows[21].purchaseEntity,'主体甲','点击之前仅保存输入框');
  reopened.run('state.filteredRows=state.demandRows.slice(0,1);applyB2bBulk(state.b2bBulkValues)');
  assert.equal(rows[0].purchaseEntity,'主体甲','与初次批量值相同的源值保持不变');
  assert.equal(rows[1].purchaseEntity,'主体丙');assert.equal(rows[2].purchaseEntity,'主体乙');
  assert.equal(rows[21].purchaseEntity,'主体乙');assert.equal(rows[21].oaProcessNo,'OA-A');
  reopened.run('applyB2bBulk({businessUnit:"部门乙",applicant:"经办乙",purchaseEntity:"",oaProcessNo:"OA-B",requiredReadyDate:"2026年12月25日"})');
  assert.equal(rows[2].oaProcessNo,'人工编号');
  assert.deepEqual([rows[21].businessUnit,rows[21].applicant,rows[21].purchaseEntity,rows[21].oaProcessNo,rows[21].requiredReadyDate],
    ['部门乙','经办乙','主体乙','OA-B','2026-12-25']);
  assert.equal(rows[21].purchaseOrderNo,'00021');assert.equal(rows[21].supplierRemarks,'备注21');
});

test('2B订单仍只批量填充空白', async () => {
  const app=loadApp(storage());await start(app,fixtures('b2b'),'b2b');
  app.run('applyB2bBulk({purchaseEntity:"甲"});applyB2bBulk({purchaseEntity:"乙"})');
  assert.equal(app.run('state.demandRows[0].purchaseEntity'),'甲');
});

test('2B及电控填写逐格即时保存，刷新恢复空白、零值、精度及批量填写，不重复累计', async () => {
  for (const category of ['b2b', 'electronic']) {
    const cache = storage(), app = loadApp(cache), records = fixtures(category);
    await start(app, records, category);
    app.run('bindEvents()');
    const events = app.elements.get('#detailTableBody').events;
    // input alone must save, even if the page closes before blur/change.
    const input = { dataset: { b2bRow: app.run('state.demandRows[0].rowId'), b2bField: 'supplierRemarks' }, value: '保存的备注' };
    events.input({ type: 'input', target: { closest: selector => selector === '[data-b2b-field]' ? input : null } });
    app.run('applyB2bEdit(state.demandRows[0].rowId,"purchaseOrderNo","0000123")');
    app.run('applyB2bEdit(state.demandRows[0].rowId,"sku","");applyB2bEdit(state.demandRows[0].rowId,"quantity","0");applyB2bEdit(state.demandRows[1].rowId,"quantity","1.2345");applyB2bEdit(state.demandRows[1].rowId,"supplierDeliveryDate","2026-12-25")');
    app.run('state.b2bBulkValues={purchaseEntity:"批量主体",oaProcessNo:"OA-001"};applyB2bBulk(state.b2bBulkValues)');
    const restored = loadApp(cache); await start(restored, records, category);
    const rows = restored.run('state.demandRows');
    assert.equal(rows.length, 2); assert.equal(rows[0].supplierRemarks, '保存的备注'); assert.equal(rows[0].sku, '');
    assert.equal(rows[0].purchaseOrderNo, category === 'electronic' ? '0000123' : undefined);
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
    records[3] = record(records[3].id, [['物料编码', '物料名称', '数量', '申请人', '供应商备注', '流程号'], ['0001', '甲', 1.2345, '申请人甲', '原备注', 'OA-1'], ['0002', '乙', 0, '申请人甲', '', 'OA-1']], '需求');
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

test('四类交付天数和生成交期保存后不随日期顺延，手选日期保留，导出按类别保留数值格式', async () => {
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
      if(material.v==='0001') { assert.equal(cell.v,0); assert.equal(cell.t,'n'); assert.equal(cell.z,category==='regular'?'0.00':'0'); }
      else assert.equal(cell.v,'');
      const quantity=sheet[X.utils.encode_cell({r:1,c:header.indexOf('数量')})];
      assert.equal(quantity.z,'0');
    }
  }
});

function feedbackEntries(book) {
  return Object.entries(book.Sheets).flatMap(([sheetName, sheet]) => {
    const headers = X.utils.sheet_to_json(sheet, { header: 1 })[0];
    const dateCol = headers.indexOf('供应商反馈交期'), daysCol = headers.indexOf('交付天数');
    const end = X.utils.decode_range(sheet['!ref']).e.r;
    return Array.from({ length: end }, (_, index) => ({
      sheetName, date: sheet[X.utils.encode_cell({ r: index + 1, c: dateCol })],
      days: sheet[X.utils.encode_cell({ r: index + 1, c: daysCol })],
      daysAddress: X.utils.encode_cell({ r: index + 1, c: daysCol }),
    }));
  });
}

const iso = cell => cell?.t === 'n' ? X.SSF.format('yyyy-mm-dd', cell.v) : cell?.v ?? '';

test('电控导出固定下载日期公式；空白、零、正数和异常天数缓存正确，公式有整数及日期范围保护', () => {
  const app = loadApp(storage());
  app.run('getBeijingToday=()=>"2026-12-01"');
  app.context.rows = ['', 0, 7, -1, 1.5, '异常', 999999999].map((days, index) => ({
    buyer: index % 2 ? '采购乙' : '采购甲', deliveryDays: days, supplierDeliveryDate: '', quantityNumber: 1,
  }));
  const result = app.run('buildDetailWorkbook(rows,false,ELECTRONIC_COLUMNS)');
  const exported = X.read(X.write(result.workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
  for (const [index, entry] of feedbackEntries(exported).entries()) {
    assert.equal(iso(entry.date), ['', '2026-12-01', '2026-12-08', '', '', '', ''][index]);
    assert.equal(entry.date.t, [1,2].includes(index) ? 'n' : 's'); assert.equal(entry.date.z, 'yyyy"年"mm"月"dd"日"');
    const formula = entry.date.f;
    assert.match(formula, /IFERROR\(/); assert.match(formula, /ISNUMBER\(/);
    assert.match(formula, /(?:MOD\([^,]+,1\)=0|INT\()/); assert.match(formula, />=0/);
    assert.match(formula, /DATE\(9999,12,31\)/);
    assert.match(formula, /DATE\(2026,12,1\)\+/); assert.doesNotMatch(formula, /TODAY|TEXT/);
    assert(formula.includes(entry.daysAddress)); assert(!formula.includes('!'));
  }
});

test('电控汇总及单表公式都引用本sheet本行天数，缓存值及原生日期一致', () => {
  const app = loadApp(storage()); app.run('getBeijingToday=()=>"2026-12-01"');
  app.context.rows = [{ buyer: '采购甲', deliveryDays: 7, quantityNumber: 1 }, { buyer: '采购乙', deliveryDays: 0, quantityNumber: 2 }];
  for (const split of [false, true]) {
    app.context.split = split;
    const result = app.run('buildDetailWorkbook(rows,split,ELECTRONIC_COLUMNS)');
    assert.equal(result.workbook.SheetNames.length, 1);
    const exported = X.read(X.write(result.workbook, { type: 'buffer', bookType: 'xlsx' }), { cellNF: true });
    for (const { date, days, daysAddress } of feedbackEntries(exported)) {
      assert.equal(iso(date), days.v === 7 ? '2026-12-08' : '2026-12-01');
      assert(date.f.includes(daysAddress)); assert(!date.f.includes('!'));
      assert.equal(date.t, 'n'); assert.equal(date.z, 'yyyy"年"mm"月"dd"日"');
    }
  }
});

test('电控源交期及手选日期含清空保持原值，网页天数生成交期可导出公式，标记缓存恢复', async () => {
  const cache = storage(), app = loadApp(cache), records = fixtures();
  records[3] = record('demand-electronic', [['物料编码', '数量', '交付天数', '供应商反馈交期'], ['0001', 1, 7, '2026-12-20'], ['0002', 2, 0, '']], '需求');
  app.run('getBeijingToday=()=>"2026-12-01"');
  await start(app, records);
  const dates = () => feedbackEntries(app.run('buildDetailWorkbook(state.demandRows,false,ELECTRONIC_COLUMNS)').workbook).map(entry => entry.date);
  assert.equal(iso(dates()[0]), '2026-12-20'); assert.equal(dates()[0].f, undefined);
  app.run('applyB2bEdit(state.demandRows[0].rowId,"deliveryDays","7")');
  assert.equal(app.run('state.demandRows[0].overrides.supplierDeliveryDateCalculated'), true);
  assert.equal(iso(dates()[0]), '2026-12-08'); assert(dates()[0].f);
  const restored = loadApp(cache); restored.run('getBeijingToday=()=>"2026-12-02"'); await start(restored, records);
  assert.equal(restored.run('state.demandRows[0].overrides.supplierDeliveryDateCalculated'), true);
  const restoredDate = feedbackEntries(restored.run('buildDetailWorkbook(state.demandRows,false,ELECTRONIC_COLUMNS)').workbook)[0].date;
  assert.equal(iso(restoredDate), '2026-12-09'); assert(restoredDate.f);
  app.run('applyB2bEdit(state.demandRows[0].rowId,"supplierDeliveryDate","2026-12-25")');
  assert.equal(app.run('state.demandRows[0].overrides.supplierDeliveryDateCalculated'), false);
  assert.equal(iso(dates()[0]), '2026-12-25'); assert.equal(dates()[0].f, undefined);
  app.run('applyB2bEdit(state.demandRows[0].rowId,"supplierDeliveryDate","")');
  assert.equal(dates()[0]?.v ?? '', ''); assert.equal(dates()[0]?.f, undefined);
  const cleared = loadApp(cache); await start(cleared, records);
  const clearedDate = feedbackEntries(cleared.run('buildDetailWorkbook(state.demandRows,false,ELECTRONIC_COLUMNS)').workbook)[0].date;
  assert.equal(clearedDate?.v ?? '', ''); assert.equal(clearedDate?.f, undefined);
  app.run('applyB2bEdit(state.demandRows[0].rowId,"deliveryDays","7");applyB2bEdit(state.demandRows[0].rowId,"deliveryDays","")');
  assert.equal(app.run('state.demandRows[0].overrides.supplierDeliveryDateCalculated'), false);
  assert.equal(iso(dates()[0]), '2026-12-08'); assert.equal(dates()[0].f, undefined);
});

test('四类上传已有天数不补算网页交期，导出空白交期含固定基准公式，保留已有交期', async () => {
  for (const category of ['regular', 'parts', 'b2b', 'electronic']) {
    const app = loadApp(storage()), records = fixtures(category);
    records[3] = record(records[3].id, [['物料编码', '数量', '交付天数', '供应商反馈交期'], ['0001', 1, 7, ''], ['0002', 2, 0, '2026-12-20']], '需求');
    await start(app, records, category);
    assert.deepEqual(plain(app.run('state.demandRows.map(row=>row.supplierDeliveryDate)')), ['', '2026-12-20']);
    const result = app.run('buildDetailWorkbook(state.demandRows,true,usesRowEditor()?getEditorColumns():COMBINED_EXPORT_COLUMNS)');
    for (const entry of feedbackEntries(result.workbook)) {
      if (entry.days.v === 7) { assert(entry.date.f); assert.doesNotMatch(entry.date.f,/TODAY/); }
      else { assert.equal(entry.date.f,undefined); assert.equal(iso(entry.date),'2026-12-20'); }
    }
    app.run('usesRowEditor()?applyB2bEdit(state.demandRows[0].rowId,"deliveryDays","7"):applySupplierEdit(getSupplierRowId(state.demandRows[0]),"deliveryDays","7")');
    const edited = app.run('buildDetailWorkbook(state.demandRows,true,usesRowEditor()?getEditorColumns():COMBINED_EXPORT_COLUMNS)');
    for (const entry of feedbackEntries(edited.workbook)) assert.equal(!!entry.date.f,entry.days.v===7);
    const restored=loadApp(app.context.window.localStorage);await start(restored,records,category);
    const cached=restored.run('buildDetailWorkbook(state.demandRows,true,usesRowEditor()?getEditorColumns():COMBINED_EXPORT_COLUMNS)');
    for (const entry of feedbackEntries(cached.workbook)) assert.equal(!!entry.date.f,entry.days.v===7,'刷新后保留交期来源标记');
  }
});
