const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict'), fs = require('node:fs/promises');
const X = require('../../vendor/xlsx.full.min.js');
(async () => {
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage();
    await page.goto((process.env.QA_URL || 'http://127.0.0.1:8940/') + 'beihuo/index.html');
    await page.waitForFunction(() => document.querySelectorAll('[data-upload]').length === 5 && !state.loading && !state.dirty);
    await page.evaluate(() => {
      state.demandRows = [{ materialCode: 'TEST-A', supplierShortName: '供应商甲', quantityNumber: 2 }, { materialCode: 'TEST-B', supplierShortName: '供应商乙', quantityNumber: 3 }];
      state.demandRows.forEach((row, index) => {
        const source = { sourceSlotId: 'file-4', sourceSheet: '合成需求', sourceRowNumber: index + 2, oaMaterialCode: row.materialCode };
        Object.assign(row, source); row.sourceRows = [source];
      });
      renderDemandDashboard();
    });
    const headers = await page.locator('.detail-table th').allTextContents();
    assert(!headers.includes('规格型号'));
    assert(!headers.includes('今天日期'));
    assert(!headers.includes('天数'));
    assert.equal(headers[headers.indexOf('供应商反馈交期') + 1], '供应商备注');
    assert.equal(await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().getAttribute('type'), 'date');
    const edit = async (key, index, value) => {
      const input = page.locator(`[data-supplier-field="${key}"]`).nth(index);
      await input.fill(value); await input.press('Tab');
      await page.waitForFunction(({ key, index, value }) => state.filteredRows[index]?.[key] === value, { key, index, value });
    };
    await edit('supplierDeliveryDate', 0, '2026-11-04');
    await edit('supplierRemarks', 0, '已与供应商确认');
    await edit('supplierRemarks', 1, '交期待反馈');
    // Invalid uploaded values must survive even though a native calendar cannot accept them.
    await page.evaluate(() => applySupplierEdit(getSupplierRowId(state.demandRows[1]), 'supplierDeliveryDate', '2026-02-30'));
    assert.equal(await page.evaluate(() => state.demandRows[1].supplierDeliveryDate), '2026-02-30');
    assert.equal(await page.locator('[data-supplier-field="supplierDeliveryDate"]').nth(1).inputValue(), '');
    assert.match(await page.locator('#detailTableBody tr').nth(1).innerText(), /原值：2026-02-30.*重新选择日期/);
    assert.equal(await page.locator('#downloadDetailButton').isDisabled(), true);
    assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(), true);
    await edit('supplierDeliveryDate', 1, '2026-12-10');
    await edit('supplierDeliveryDate', 1, '');
    assert.equal(await page.locator('#downloadDetailButton').isEnabled(), true);
    for (const button of ['#downloadDetailButton', '#downloadBuyerWorkbookButton']) {
      const pending = page.waitForEvent('download'); await page.locator(button).click();
      const download = await pending;
      if (process.env.QA_EXPORT_PATH) await download.saveAs(process.env.QA_EXPORT_PATH);
      const book = X.read(await fs.readFile(await download.path()), { type: 'buffer', cellNF: true });
      assert.equal(book.Custprops?.KSOReadingLayout, true);
      for (const sheet of Object.values(book.Sheets)) {
        const rows = X.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        const dateCol = rows[0].indexOf('供应商反馈交期'), noteCol = rows[0].indexOf('供应商备注');
        assert.equal(rows[0][dateCol + 1], '采购单订单号');
        assert(!rows[0].includes('今天日期')); assert(!rows[0].includes('天数'));
        assert.deepEqual(rows.slice(1).map(row => row[noteCol]), ['已与供应商确认', '交期待反馈']);
        assert.equal(rows[2][dateCol], '');
        assert(!Object.values(sheet).some(cell => cell?.f));
        const dateCell = sheet[X.utils.encode_cell({ r: 1, c: dateCol })];
        assert.equal(dateCell.t, 'n'); assert.equal(X.SSF.format('yyyy-mm-dd', dateCell.v), '2026-11-04');
      }
    }
    await edit('supplierDeliveryDate', 0, '');
    assert.equal(await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().inputValue(), '');
    await page.evaluate(() => {
      saveCategoryView();
      for (const category of ['parts']) {
        const view = state.categoryViews.get(category);
        view.dirty = false;
        view.demandRows = state.demandRows.map(row => ({ ...row, sourceRows: row.sourceRows.map(source => ({ ...source })) }));
      }
    });
    for (const category of ['parts']) {
      await page.locator(`[data-category="${category}"]`).click();
      await page.waitForFunction(id => state.activeCategory === id && !state.loading && !state.dirty, category);
      assert.equal(await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().getAttribute('type'), 'date');
      await edit('supplierDeliveryDate', 0, '2026-12-11');
      await edit('supplierDeliveryDate', 0, '');
    }
    console.log('PASS native calendar dates in regular/parts, remarks, blank/invalid source dates preserved, both downloads use values without date formulas');
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
