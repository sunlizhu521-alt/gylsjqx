const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict'), fs = require('node:fs/promises');
const X = require('../../vendor/xlsx.full.min.js');
(async () => {
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage(), errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto((process.env.QA_URL || 'http://127.0.0.1:8948/') + 'beihuo/index.html');
    await page.waitForFunction(() => !state.loading && !state.dirty && document.querySelector('[data-upload]'));
    const options = key => page.locator(`[data-filter-key="${key}"]:not([value="__all__"])`).evaluateAll(inputs => inputs.map(input => input.value).sort());
    const choose = async (key, value, checked = true) => {
      const input = page.locator(`[data-filter-key="${key}"][value="${value}"]`);
      if (!await input.isVisible()) await page.locator(`[data-filter-button="${key}"]`).click();
      await input.setChecked(checked);
    };
    for (const category of ['regular', 'b2b', 'electronic', 'parts']) {
      await page.locator(`button[data-category="${category}"]`).click();
      await page.waitForFunction(category => state.activeCategory === category && !state.loading && !state.dirty, category);
      await page.evaluate(() => {
        state.demandRows = [
          ['A', '国内', '轮椅', '系列甲', '一组', '李奇', '甲供应商', '是'],
          ['B', '海外', '助行器', '系列乙', '二组', '徐英', '乙供应商', '否'],
          ['C', '国内', '助行器', '系列丙', '二组', '徐英', '丙供应商', '是'],
        ].map(([materialCode, businessUnit, productLine, salesSeries, purchaseGroup, buyer, supplierShortName, materialCodeValid], index) => ({
          rowId: materialCode, materialCode, businessUnit, productLine, salesSeries, purchaseGroup, buyer, supplierShortName, materialCodeValid,
          quantity: String(index + 1), quantityNumber: index + 1, minimumOrderQuantity: '', overrides: {}, sourceRows: [{ sourceRowNumber: index + 2, sourceSheet: '合成需求' }],
        }));
        resetAllFilterState(); rebuildFilterOptions(); renderDemandDashboard();
      });
      await choose('businessUnit', '国内');
      assert.deepEqual(await options('supplierShortName'), ['丙供应商', '甲供应商']);
      assert.deepEqual(await options('materialCodeValid'), ['是']);
      assert.deepEqual(await options('businessUnit'), ['国内', '海外']);
      await choose('buyer', '徐英');
      assert.deepEqual(await options('productLine'), ['助行器']);
      assert.deepEqual(await options('supplierShortName'), ['丙供应商']);
      assert.deepEqual(await page.evaluate(() => state.filteredRows.map(row => row.materialCode)), ['C']);
      await choose('buyer', '李奇');
      assert.equal(await page.evaluate(() => state.filteredRows.length), 2, 'same filter keeps multiple selection');
      await choose('buyer', '徐英', false);
      assert.deepEqual(await options('supplierShortName'), ['甲供应商']);
      assert.equal(await page.locator('#downloadBuyerWorkbookButton').isEnabled(), true, category);
      const pending = page.waitForEvent('download'); await page.locator('#downloadBuyerWorkbookButton').click();
      const book = X.read(await fs.readFile(await (await pending).path()));
      assert.deepEqual(book.SheetNames, ['汇总', '李奇']);
      assert.equal(X.utils.sheet_to_json(book.Sheets.汇总).length, 1);
      await page.locator('#clearFiltersButton').click();
      assert.equal(await page.evaluate(() => state.filteredRows.length), 3);
      assert.deepEqual(await options('materialCodeValid'), ['否', '是']);
      await choose('materialCodeValid', '否');
      assert.deepEqual(await options('buyer'), ['徐英']);
      assert.deepEqual(await options('businessUnit'), ['海外']);
      await page.locator('#clearFiltersButton').click();
    }
    assert.deepEqual(errors, []);
    console.log('PASS all four categories: cross-filter options, same-field multi-select, clear/reset, and filtered workbook downloads');
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
