const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const os = require('node:os');
const path = require('node:path');
const X = require('../../vendor/xlsx.full.min.js');
function file(name, rows, sheetName = '数据') {
  const book = X.utils.book_new();
  X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheetName);
  return { name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(X.write(book, { type: 'buffer', bookType: 'xlsx' })) };
}

(async () => {
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage({ viewport: { width: 1500, height: 1000 }, acceptDownloads: true });
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.goto((process.env.QA_URL || 'http://127.0.0.1:8957/') + 'beihuo/index.html', { waitUntil: 'networkidle' });
    const button = page.locator('#downloadReviewButton');
    assert.equal(await button.isDisabled(), true);
    const upload = async (slot, source) => {
      await page.locator(`[data-upload="${slot}"]`).setInputFiles(source);
      await page.waitForFunction(({ slot, name }) => state.records.get(slot)?.name === name && !libraryPending && !state.loading, { slot, name: source.name });
    };
    await upload('file-1', file('合成商品.xlsx', [['物料编码', '', 'SKU', '物料名称', '销售产品线', '销售系列'], ['GOOD', '', 'SKU甲', '正常物料', '产品线甲', '系列甲']]));
    await upload('file-2', file('合成分工.xlsx', [
      ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称'],
      ...Array.from({ length: 21 }, (_, i) => [['00' + i, 'A' + i, '甲', '合成供应商'], ['00' + i, 'B' + i, '甲', '合成供应商']]).flat(),
      ['GOOD', 'GOOD', '甲', '合成供应商'],
    ], '产品线明细'));
    await upload('file-3', file('合成花名册.xlsx', [['姓名', '一级部门'], ['张三', '事业部甲']]));
    for (const [category, slot, label] of [['regular', 'file-4', '常规备货'], ['b2b', 'demand-b2b', '2B订单'], ['electronic', 'demand-electronic', '电控部门订单'], ['parts', 'demand-parts', '配件需求']]) {
      await page.locator(`#category-tab-${category}`).click();
      await page.waitForFunction(category => state.activeCategory === category && !state.loading, category);
      await upload(slot, file('合成' + label + '.xlsx', [
        ['识别码', '数量', '申请人', '流程编号', '采购主体', '品名', '供应商反馈交期', '供应商备注', '规格型号', '单位', 'SKU'],
        ...Array.from({ length: 21 }, (_, i) => ['00' + i, i === 0 ? 0 : i === 1 ? '未知' : 1.5, '张三', 'OA' + i, '主体甲', '物料' + i, '2026-12-20', '手工保留内容', '规格甲', '件', '源SKU' + i]),
        ['GOOD', 10, '张三', 'OA正常', '主体甲', '正常物料'],
      ]));
      await page.waitForFunction(() => state.demandRows.length === 22 && !state.dirty && !state.loading);
      assert.equal(await button.innerText(), '导出本类全部待核对（21）');
      await page.locator('[data-filter-button="materialCodeValid"]').click();
      await page.locator('[data-filter-key="materialCodeValid"][value="是"]').check();
      assert.equal(await page.locator('#detailTableBody tr').count(), 1);
      if (['b2b', 'electronic'].includes(category)) assert.equal(await page.locator('#downloadDetailButton').isDisabled(), true);
      assert.equal(await button.isEnabled(), true);
      const downloading = page.waitForEvent('download');
      await button.click();
      const download = await downloading, bytes = await fs.readFile(await download.path());
      assert(download.suggestedFilename().includes(label));
      assert(download.suggestedFilename().endsWith('-待核对.xlsx'));
      const book = X.read(bytes, { type: 'buffer', cellNF: true, cellStyles: true });
      assert.deepEqual(book.SheetNames, ['待核对']);
      const sheet = book.Sheets['待核对'], rows = X.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      const value = (r, name) => rows[r][rows[0].indexOf(name)];
      assert.deepEqual(rows[0], ['流程编号', '申请人', '识别码', 'SKU', '品名', '数量']);
      assert.equal(sheet['!ref'], 'A1:F22');
      assert.equal(rows.length, 22);
      assert.equal(value(1, '数量'), 0); assert.equal(value(2, '数量'), ''); assert.equal(value(3, '数量'), 1.5);
      assert.equal(sheet[X.utils.encode_cell({ r: 3, c: rows[0].indexOf('数量') })].z, '0');
      assert.equal(value(1, '识别码'), '000');
      assert.equal(value(1, '流程编号'), 'OA0');
      assert.equal(value(1, '申请人'), '张三');
      assert.equal(value(1, 'SKU'), '源SKU0');
      assert.equal(value(1, '品名'), '物料0');
      assert.deepEqual(rows.slice(1).map(row => row[2]), Array.from({ length: 21 }, (_, i) => '00' + i));
      assert.equal(sheet['!autofilter'].ref, sheet['!ref']);
      assert.equal(Object.values(sheet).some(cell => cell?.f), false);
      const xml = await page.evaluate(async bytes => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes));
        return { sheet: await zip.file('xl/worksheets/sheet1.xml').async('string'), styles: await zip.file('xl/styles.xml').async('string'), table: Object.keys(zip.files).some(name => name.startsWith('xl/tables/')) };
      }, [...bytes]);
      assert.match(xml.styles, /wrapText="1"/);
      assert.doesNotMatch(xml.sheet, /hidden="1"|<filterColumn|<sheetProtection/);
      assert.equal(xml.table, false);
      assert.equal(await button.isEnabled(), true);
      await page.locator('#clearFiltersButton').click();
    }
    await page.locator('#downloadReviewButton').scrollIntoViewIfNeeded();
    await page.screenshot({ path: path.join(os.tmpdir(), 'beihuo-review-export.png') });
    assert.deepEqual(errors, []);
    console.log('PASS four-category upload, exact six-column pending export across filters/pages, original identifiers, SKU and product name, zero/blank/precision, integer formatting, filters, wrap and no formulas');
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
