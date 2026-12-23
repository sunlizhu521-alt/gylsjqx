const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const X = require('../../vendor/xlsx.full.min.js');
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const HEADERS = ['采购单订单下单人','是否新加坡公司下单','事业部','申请人','采购主体','供应商简称','正确物料编码','SKU','名称','数量','0A备货号','采购分工明细是否存在','交付天数','供应商反馈交期','供应商备注','要求货好时间','起订量','生产周期','起订量是否满足','备注信息'];
const DOWNLOAD_HEADERS = [...HEADERS.slice(0,14), '采购单订单号', ...HEADERS.slice(14)];
function file(name, rows, sheet = '数据', extra = {}) {
  const book = X.utils.book_new();
  X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheet);
  for (const [key, data] of Object.entries(extra)) X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(data), key);
  return { name, mimeType: MIME, buffer: Buffer.from(X.write(book, { type: 'buffer', bookType: 'xlsx' })) };
}
const division = suffix => file('合成采购分工' + suffix + '.xlsx', [
  ['备货OA物料编码','正确物料编码','采购下单人','供应商简称','供应商名称','起订量','生产周期'],
  ['0001','C0001','维度采购甲' + suffix,'合成供应商','合成供应商',5,'15天'],
  ['0002','C0002','维度采购乙' + suffix,'合成供应商','合成供应商',10,'30天'],
], '产品线明细');
const shared = {
  'file-1': file('合成商品.xlsx', [
    ['物料编码','','SKU','物料名称','销售产品线','销售系列'],
    ['C0001','','DIM-SKU-1','维度名称一','产品线','系列'],
    ['C0002','','DIM-SKU-2','维度名称二','产品线','系列'],
  ]),
  'file-2': division(''),
  'file-3': file('合成花名册.xlsx', [['姓名','一级部门'],['已有申请人','已有事业部']]),
};
const demand = (name, count = 43) => file(name, [
  ['物料编码','数量','申请人','采购主体','0A备货号','要求货好时间','下单sku','SKU','产品名称','对接采购','采购 反馈','采购反馈'],
  ...Array.from({ length: count }, (_, i) => [i % 2 ? '0002' : '0001', i === 42 ? 32 : 6,
    i === 0 ? '已有申请人' : '', i === 0 ? '已有主体' : '', i === 0 ? 'OA-原值' : '', i === 0 ? '2026-12-10' : '',
    '源下单SKU', '源SKU', '源名称', '源采购人', '配件说明', '库存足够']),
  [], ['', { t: 'n', v: count === 43 ? 284 : count * 6, f: `SUM(B2:B${count + 1})` }],
], '订单', { 配件说明: [['SPARE PART SKU','配件名称'],['源SKU','配件说明不另计数量']] });

(async () => {
  const target = process.env.BEIHUO_URL || (process.env.QA_URL || 'http://127.0.0.1:8948/') + 'beihuo/index.html';
  const out = process.env.QA_ARTIFACT_DIR || '/private/tmp/beihuo-b2b-edit';
  await fs.mkdir(out, { recursive: true });
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const context = await browser.newContext({ viewport: { width: 1600, height: 1050 }, acceptDownloads: true });
    const page = await context.newPage(), errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.clock.setFixedTime(new Date('2026-11-30T02:00:00Z'));
    await context.route('**/*', route => new URL(route.request().url()).origin === new URL(target).origin ? route.continue() : route.abort());
    await page.goto(target, { waitUntil: 'networkidle' });
    await page.locator('#demandSlot [data-upload]').waitFor();
    const choose = async category => {
      await page.locator(`[data-category="${category}"]`).click();
      await page.waitForFunction(id => state.activeCategory === id && !state.loading && !state.dirty, category);
    };
    const upload = async (id, source) => {
      await page.locator(`[data-upload="${id}"]`).setInputFiles(source);
      await page.waitForFunction(({ id, name }) => state.records.get(id)?.name === name && !state.loading && !state.dirty && !libraryPending, { id, name: source.name });
    };
    await choose('b2b');
    for (const [id, source] of Object.entries(shared)) await upload(id, source);
    await upload('demand-b2b', demand('合成西班牙订单.xlsx'));
    assert.equal(await page.evaluate(() => state.demandRows.length), 43);
    assert.equal(await page.evaluate(() => state.demandRows.reduce((sum, row) => sum + row.quantityNumber, 0)), 284);
    assert.deepEqual(await page.locator('#detailTableHead th').allTextContents(), HEADERS);
    const id = await page.evaluate(() => state.demandRows.find(row => row.sourceRowNumber === 2).rowId);
    const field = (key, rowId = id) => page.locator(`[data-b2b-row=${JSON.stringify(rowId)}][data-b2b-field="${key}"]`);
    const edit = async (key, value, rowId = id) => {
      await field(key, rowId).fill(value); await field(key, rowId).press('Tab');
      await page.waitForFunction(({ rowId, key, value }) => state.demandRows.find(row => row.rowId === rowId)?.overrides[key] === value, { rowId, key, value });
    };
    assert.equal(await field('buyer').inputValue(), '维度采购甲');
    assert.equal(await field('sku').inputValue(), 'DIM-SKU-1');
    assert.equal(await field('materialName').inputValue(), '维度名称一');
    assert.match(await field('remarks').count() ? await field('remarks').inputValue() : await field('stockReason').inputValue(), /配件说明.*库存足够/);
    await edit('materialName', '手工名称');
    await edit('buyer', '手工采购人');
    await edit('applicant', '手工申请人');
    await edit('businessUnit', '手工事业部');
    await edit('quantity', '8.5');
    await edit('materialCode', 'C0002');
    assert.equal(await field('sku').inputValue(), 'DIM-SKU-2');
    assert.equal(await field('materialName').inputValue(), '手工名称');
    assert.equal(await field('buyer').inputValue(), '手工采购人');
    assert.equal(await field('minimumOrderQuantity').inputValue(), '10');
    assert.equal(await field('productionCycle').inputValue(), '30天');
    assert.equal(await page.evaluate(id => state.demandRows.find(row => row.rowId === id).minimumOrderStatus, id), '不满足');
    await edit('minimumOrderQuantity', '8');
    assert.equal(await field('supplierDeliveryDate').getAttribute('type'), 'date');
    await edit('supplierDeliveryDate', '2026-12-01');
    await edit('supplierDeliveryDate', '');
    assert.equal(await field('supplierDeliveryDate').inputValue(), '');
    await edit('supplierDeliveryDate', '2026-12-03');
    await edit('supplierRemarks', '手工供应商备注');
    assert.equal(await page.evaluate(id => state.demandRows.find(row => row.rowId === id).minimumOrderStatus, id), '满足');
    assert.equal(await page.evaluate(id => state.filteredRows.find(row => row.rowId === id).supplierDeliveryDate, id), '2026-12-03');
    const values = { businessUnit: '批量事业部', applicant: '批量申请人', purchaseEntity: '批量主体', oaProcessNo: 'OA-批量', requiredReadyDate: '2026-12-20' };
    for (const [key, value] of Object.entries(values)) await page.locator(`[data-b2b-bulk="${key}"]`).fill(value);
    await page.locator('#applyB2bBulkButton').click();
    const rows = await page.evaluate(() => state.demandRows.map(row => ({ rowId: row.rowId, applicant: row.applicant, businessUnit: row.businessUnit, purchaseEntity: row.purchaseEntity, oaProcessNo: row.oaProcessNo, requiredReadyDate: row.requiredReadyDate })));
    const first = rows.find(row => row.rowId === id);
    assert.deepEqual([first.applicant, first.businessUnit, first.purchaseEntity, first.oaProcessNo, first.requiredReadyDate], ['手工申请人','手工事业部','已有主体','OA-原值','2026-12-10']);
    for (const row of rows.filter(row => row.rowId !== id)) for (const [key, value] of Object.entries(values)) assert.equal(row[key], value, 'bulk applies across all pages');
    await page.locator('[data-filter-button="businessUnit"]').click();
    await page.locator('[data-filter-key="businessUnit"][value="批量事业部"]').check();
    assert.equal(await page.evaluate(() => state.filteredRows.length), 42);
    await page.locator('#clearFiltersButton').click();
    await page.locator('#nextPageButton').click();
    const laterId = await page.locator('[data-b2b-field="quantity"]').first().getAttribute('data-b2b-row');
    await edit('quantity', '9', laterId);
    await choose('regular');
    assert.equal(await page.locator('#detailTableHead th').count(), 20);
    assert.equal(await page.locator('#b2bBulkFields').isHidden(), true);
    await choose('b2b');
    assert.equal(await page.evaluate(() => state.currentPage), 2);
    assert.equal(await field('quantity', laterId).inputValue(), '9');
    await page.locator('#previousPageButton').click();
    await upload('file-2', division('更新'));
    assert.equal(await field('buyer').inputValue(), '手工采购人');
    assert.equal(await field('materialName').inputValue(), '手工名称');
    assert.equal(await field('quantity').inputValue(), '8.5');
    assert.equal(await page.evaluate(() => state.demandRows.find(row => row.sourceRowNumber === 3).buyer), '维度采购乙更新');
    await page.locator('[data-apply="demand-b2b"]').click();
    await page.waitForFunction(() => !state.loading && !state.dirty && !libraryPending);
    assert.equal(await field('buyer').inputValue(), '手工采购人', 'applying the same file preserves manual values');
    assert.equal(await field('quantity').inputValue(), '8.5');
    assert.equal(await field('materialName').inputValue(), '手工名称');

    for (const [key, bad, good] of [['quantity','abc','8.5'],['supplierDeliveryDate','2026-02-30','2026-12-03'],['requiredReadyDate','2026-02-30','2026-12-10']]) {
      if (key === 'supplierDeliveryDate') {
        await page.evaluate(({ id, key, bad }) => applyB2bEdit(id, key, bad), { id, key, bad });
        assert.equal(await page.evaluate(id => state.demandRows.find(row => row.rowId === id).supplierDeliveryDate, id), bad);
        assert.equal(await field(key).inputValue(), '');
        assert.match(await field(key).locator('..').innerText(), /原值：2026-02-30.*重新选择日期/);
      } else await edit(key, bad);
      assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(), true, key + ' invalid disables download');
      assert.equal(await page.locator('#b2bEditWarnings').isVisible(), true);
      await edit(key, good);
      assert.equal(await page.locator('#downloadBuyerWorkbookButton').isEnabled(), true, key + ' corrected enables download: ' + JSON.stringify(await page.evaluate(() => ({ issues: b2bValidationIssues(), dirty: state.dirty, loading: state.loading, pending: libraryPending, filtered: state.filteredRows.length })))) ;
    }
    async function download(button) {
      const pending = page.waitForEvent('download');
      await page.locator(button).click();
      const result = await pending;
      return { name: result.suggestedFilename(), bytes: await fs.readFile(await result.path()) };
    }
    const combined = await download('#downloadBuyerWorkbookButton');
    assert.equal(combined.name, '2026-11-30-合并-2B订单+手工申请人&批量申请人.xlsx');
    const book = X.read(combined.bytes, { cellNF: true, cellStyles: true });
    assert.equal(book.SheetNames[0], '汇总');
    assert.deepEqual(book.SheetNames, ['汇总']);
    const exported = X.utils.sheet_to_json(book.Sheets.汇总, { header: 1 });
    assert.deepEqual(exported[0], DOWNLOAD_HEADERS);
    assert.equal(exported.length, 44);
    assert.equal(exported.slice(1).reduce((sum, row) => sum + row[9], 0), 289.5);
    for (const sheet of Object.values(book.Sheets)) {
      assert.deepEqual(X.utils.sheet_to_json(sheet, { header: 1 })[0], DOWNLOAD_HEADERS);
      assert.equal(sheet['!autofilter'].ref, sheet['!ref']);
      assert.equal(sheet.G2.t, 's');
      assert.equal(sheet.J2.t, 'n');
    }
    const manual = exported.findIndex(row => row[0] === '手工采购人' && row[8] === '手工名称');
    assert(manual > 0);
    assert.equal(book.Sheets.汇总['J'+(manual + 1)].v, 8.5);
    assert.equal(book.Sheets.汇总['J'+(manual + 1)].w, '9');
    const deliveryCol = DOWNLOAD_HEADERS.indexOf('供应商反馈交期'), noteCol = DOWNLOAD_HEADERS.indexOf('供应商备注');
    const dateCell = book.Sheets.汇总[X.utils.encode_cell({ r: manual, c: deliveryCol })];
    assert.equal(X.SSF.format('yyyy-mm-dd', dateCell.v), '2026-12-03');
    assert.equal(exported[manual][noteCol], '手工供应商备注');
    assert.equal(dateCell.f, undefined);
    const zipped = await download('#downloadDetailButton');
    assert.match(zipped.name, /2B订单\+手工申请人&批量申请人\.zip$/);
    const members = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      return Promise.all(Object.keys(zip.files).map(async name => ({ name, bytes: [...await zip.file(name).async('uint8array')] })));
    }, [...zipped.bytes]);
    assert(members.some(member => /手工申请人-\d+-手工采购人\.xlsx$/.test(member.name)));
    for (const member of members) {
      const item = X.read(new Uint8Array(member.bytes));
      assert.deepEqual(X.utils.sheet_to_json(item.Sheets[item.SheetNames[0]], { header: 1 })[0], DOWNLOAD_HEADERS);
    }
    await page.locator('.detail-panel').screenshot({ path: out + '/b2b-editor-desktop.png' });
    await page.setViewportSize({ width: 600, height: 950 });
    assert.equal(await page.locator('#slotGrid').evaluate(el => new Set([...el.children].map(child => Math.round(child.getBoundingClientRect().top))).size), 1);
    await page.locator('.detail-panel').screenshot({ path: out + '/b2b-editor-mobile.png' });
    await upload('demand-b2b', demand('替换2B.xlsx', 2));
    assert.equal(await page.evaluate(() => state.demandRows.length), 2);
    assert.equal(await page.evaluate(() => state.demandRows[0].quantityNumber), 6);
    assert.equal(await field('buyer', await page.evaluate(() => state.demandRows[0].rowId)).inputValue(), '维度采购甲更新');
    assert.equal(await page.evaluate(() => state.demandRows[1].applicant), '');
    await page.reload({ waitUntil: 'networkidle' });
    await page.locator('#demandSlot [data-upload]').waitFor();
    await choose('b2b');
    assert.equal(await page.evaluate(() => state.demandRows.length), 2);
    await upload('demand-b2b', file('合成缺编码明细.xlsx', [
      ['物料编码','数量'], ['0001',1], ['',4], ['0002',2], ['合计',7],
    ], '需求'));
    assert.equal(await page.evaluate(() => state.demandRows.length), 3, 'quantity-only detail is retained rather than guessed to be a footer');
    assert.equal(await page.evaluate(() => state.demandRows.reduce((sum, row) => sum + row.quantityNumber, 0)), 7);
    assert.equal(await page.evaluate(() => state.demandRows.find(row => row.sourceRowNumber === 3).quantityNumber), 4);
    assert.equal(await page.locator('#materialCodeWarnings').isVisible(), true);
    assert.deepEqual(errors, []);
    console.log(JSON.stringify({ status: 'PASS', target, sourceRows: 43, originalQuantity: 284, footerExcluded: true, previewColumns: 20, downloadColumns: 21, editsAndReLookup: true, manualPreservation: true, bulkAcrossPages: true, filtersAndTabs: true, invalidValuesBlock: true, combinedAndZip: true, sourceReplacement: true, errors }));
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
