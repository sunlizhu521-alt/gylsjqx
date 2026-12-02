const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const XLSX = require('../../vendor/xlsx.full.min.js');

function uploadFile(rows, sheetName, name) {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), sheetName);
  return { name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' })) };
}

(async () => {
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, timezoneId: 'America/Los_Angeles' });
    await page.clock.install({ time: new Date('2026-11-05T16:30:00Z') });
    const errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.goto((process.env.QA_URL || 'http://127.0.0.1:8940/') + 'beihuo/index.html');
    await page.waitForFunction(() => document.querySelectorAll('[data-upload]').length === 5);
    assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(), true);

    const longPrefix = '非常长的采购下单人名称用于验证工作表名称截断后仍然不会发生重名';
    const buyers = [...Array(23).fill('李奇'), '徐英', '', '甲/乙', '甲:乙', longPrefix + '甲', longPrefix + '乙'];
    const records = buyers.map((buyer, index) => ({ buyer, productionCycle: ['30天', '', 0, 45][index % 4], code: `00${String(index + 1).padStart(4, '0')}`, purchaseEntity: index % 2 ? '' : '原采购主体', quantity: index === 0 ? 0 : index === 1 ? 1.5 : index === 2 ? '' : index + 1, reason: `合成原因-${index + 1}\n第二段` }));
    const categoryHeader = Array(22).fill('');
    for (const [index, label] of [[0, '物料编码'], [2, 'SKU'], [3, '物料名称'], [6, '销售产品线'], [7, '销售系列'], [21, '采购组']]) categoryHeader[index] = label;
    const categoryRows = records.map((record, index) => {
      const row = Array(22).fill('');
      for (const [column, value] of [[0, record.code], [2, `SKU-${index + 1}`], [3, `测试物料-${index + 1}`], [6, '测试产品线'], [7, '测试系列'], [21, '测试组']]) row[column] = value;
      return row;
    });
    const uploads = [
      uploadFile([categoryHeader, ...categoryRows], 'Dim-YL医疗器械商品分类', '合成商品分类.xlsx'),
      uploadFile([['生产周期', '物料编码', '采购下单人', '供应商简称', '采购组', '起订量'], ...records.map(record => [record.productionCycle, record.code, record.buyer, '测试供应商', '测试组', 10])], '产品线明细', '合成采购分工.xlsx'),
      uploadFile([['姓名', '一级部门'], ['测试申请人', '测试事业部']], '花名册', '合成花名册.xlsx'),
      uploadFile([['识别码', '数量', '创建人', '流程号', '备货原因', '采购主体', '要求货好时间'], ...records.map((record, index) => [record.code, record.quantity, '测试申请人', `TEST-OA-${index + 1}`, record.reason, record.purchaseEntity, '2026-12-01'])], '备货需求', '合成备货需求.xlsx'),
    ];
    for (const [index, file] of uploads.entries()) {
      await page.locator(`[data-upload="file-${index + 1}"]`).setInputFiles(file);
      await page.waitForFunction(count => document.querySelector('#uploadedCount').textContent === String(count), index + 1);
    }
    await page.waitForFunction(count => state.filteredRows.length === count, records.length);
    assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(), false);
    assert.equal(await page.locator('#detailTableBody tr').count(), 20);
    assert(!(await page.locator('.detail-table').innerText()).includes('合成原因-'));
    await page.locator('#purchaseEntityInput').fill('手填采购主体');
    const headers = await page.locator('.detail-table th').allTextContents();
    assert.equal(headers.indexOf('采购主体') + 1, headers.indexOf('供应商简称'));
    assert.equal(headers.indexOf('起订量') + 1, headers.indexOf('生产周期'));
    assert.deepEqual(await page.locator(`#detailTableBody tr td:nth-child(${headers.indexOf('生产周期') + 1})`).allTextContents(), records.slice(0, 20).map(record => String(record.productionCycle)));
    assert.deepEqual(await page.locator('#detailTableBody tr td:nth-child(5)').allTextContents(), records.slice(0, 20).map(record => record.purchaseEntity || '手填采购主体'));
    await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().fill('2026-11-08');
    await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().press('Tab');
    await page.locator('[data-supplier-field="supplierRemarks"]').first().fill('供应商已确认');
    await page.locator('[data-supplier-field="supplierRemarks"]').first().press('Tab');

    async function downloadCombined() {
      const event = page.waitForEvent('download');
      await page.locator('#downloadBuyerWorkbookButton').click();
      const download = await event;
      assert.equal(download.suggestedFilename(), '2026-11-06-合成备货需求-常规备货+测试申请人.xlsx');
      const bytes = await fs.readFile(await download.path());
      const workbook = XLSX.read(bytes, { type: 'buffer', cellNF: true, cellStyles: true });
      const { xmls, styles } = await page.evaluate(async bytes => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes));
        const xmls = await Promise.all(Object.keys(zip.files).filter(path => /^xl\/worksheets\/sheet\d+\.xml$/.test(path)).map(async path => ({ path, text: await zip.file(path).async('string') })));
        return { xmls, styles: await zip.file('xl/styles.xml').async('string') };
      }, [...bytes]);
      const alignments = [...styles.matchAll(/<alignment\b[^>]*\/>/g)].map(match => match[0]);
      assert.equal(alignments.length, 11);
      assert(alignments.every(style => style.includes('wrapText="0"') && style.includes('horizontal="center"') && style.includes('vertical="center"')));
      assert.equal((styles.match(/style="thin"><color rgb="FF404040"/g)||[]).length,4);
      assert.equal((styles.match(/style="hair"><color rgb="FF404040"/g)||[]).length,4);
      const xfs=[...styles.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/)[1].matchAll(/<xf\b[^>]*>/g)].map(match=>match[0]);
      assert.match(xfs[1],/borderId="1"/);
      assert(xfs.slice(2,6).every(xf=>xf.includes('borderId="2"')));
      assert(xfs.slice(6,10).every(xf=>xf.includes('borderId="0"')));
      for(const [index,{text}] of xmls.entries()) {
        const sheet=workbook.Sheets[workbook.SheetNames[index]];
        assert.equal(sheet['!autofilter'].ref, sheet['!ref'], `${workbook.SheetNames[index]} filter covers all columns and rows`);
        const activeRows=new Set(),activeColumns=new Set();
        for(const [address,cell] of Object.entries(sheet)) {
          if(!/^[A-Z]+\d+$/.test(address)||cell.v==null||String(cell.v).trim()==='')continue;
          const location=XLSX.utils.decode_cell(address);activeRows.add(location.r);activeColumns.add(location.c);
        }
        for(const match of text.matchAll(/<c\b([^>]*)>/g)) {
          const address=match[1].match(/\br="([A-Z]+\d+)"/)?.[1];if(!address)continue;
          const style=Number(match[1].match(/\bs="(\d+)"/)?.[1]||0),row=Number(address.match(/\d+/)[0]);
          const location=XLSX.utils.decode_cell(address);
          const expected=row===1?'1':activeRows.has(location.r)&&activeColumns.has(location.c)?'2':'0';
          assert.equal(xfs[style].match(/borderId="(\d+)"/)[1],expected,`${workbook.SheetNames[index]}!${address} border`);
        }
      }
      return { workbook, xmls };
    }

    const { workbook, xmls } = await downloadCombined();
    assert.equal(workbook.SheetNames.length, 8);
    assert.equal(workbook.SheetNames[0], '汇总');
    const summaryRows = XLSX.utils.sheet_to_json(workbook.Sheets.汇总, { header: 1, defval: '' });
    assert.deepEqual(summaryRows.slice(1).map(row => row[6]), await page.evaluate(() => state.filteredRows.map(row => row.materialCode)));
    assert.equal(new Set(workbook.SheetNames.map(name => name.toLowerCase())).size, 8);
    assert(workbook.SheetNames.includes('未填写下单人'));
    assert(workbook.SheetNames.every(name => name.length <= 31 && !/[\[\]:*?/\\]/.test(name)));
    assert.equal(workbook.Custprops.KSOReadingLayout, true);
    const seen = [];
    for (const name of workbook.SheetNames) {
      const sheet = workbook.Sheets[name];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      assert.equal(rows[0].length, 21);
      assert(!rows[0].includes('今天日期'));assert(!rows[0].includes('天数'));assert(rows[0].includes('交付天数'));
      const col = label => rows[0].indexOf(label);
      assert.equal(rows[0][1], '是否新加坡公司下单');
      assert.equal(rows[0][0], '采购单订单下单人');
      assert.deepEqual(rows[0].slice(4, 6), ['采购主体', '供应商简称']);
      assert.equal(rows[0][6], '正确物料编码');
      assert.equal(rows[0].at(-1), '备货原因');
      assert.equal(rows[0][col('采购单订单号') + 1], '备货OA的物料编码');
      assert(!rows[0].includes('采购分工明细是否存在'));
      if (name !== '汇总') assert.equal(new Set(rows.slice(1).map(row => row[0])).size, 1, `one buyer per sheet: ${name}`);
      assert(sheet['!cols'].every(column => column.width > 0));
      for (const [index, row] of rows.slice(1).entries()) {
        const source = records.find(record => record.code === row[6]);
        assert(source, `known material ${row[6]}`);
        assert.equal(row[0], source.buyer);
        assert.equal(row[9], source.quantity);
        assert.equal(row[4], source.purchaseEntity || '手填采购主体');
        assert.equal(row[col('备货OA的物料编码')], source.code, 'legacy source code is retained');
        assert.equal(sheet[XLSX.utils.encode_cell({ r: index + 1, c: col('备货OA的物料编码') })].t, 's');
        assert.equal(row[col('起订量')], '10');
        assert.equal(row[col('生产周期')], String(source.productionCycle));
        assert.equal(row[col('备货原因')], source.reason.replace(/\n/g, ' '));
        assert(row.every(value => typeof value !== 'string' || !/[\r\n\u2028\u2029]/.test(value)));
        assert.equal(row[1], '', 'optional Singapore source is not uploaded');
        const r = index + 2;
        assert.equal(row[col('供应商反馈交期')], source === records[0] ? '2026-11-08' : '');
        assert.equal(row[col('供应商备注')], source === records[0] ? '供应商已确认' : '');
        assert(!Object.values(sheet).some(cell => cell?.f));
        assert.equal(sheet[`J${r}`].z, '0');
        if (source.quantity !== '') assert.equal(sheet[`J${r}`].t, 'n');
        if (name !== '汇总') seen.push(row[6]);
      }
    }
    assert.deepEqual([...seen].sort(), records.map(record => record.code).sort());
    assert.equal(XLSX.utils.decode_range(workbook.Sheets['李奇']['!ref']).e.r, 23, 'include rows beyond the first preview page');
    assert.equal(workbook.Sheets['李奇'].M2.v, '2026-11-08');
    assert.equal(workbook.Sheets['李奇'].N2.v, '供应商已确认');
    assert.equal(xmls.length, 8);
    for (const { text } of xmls) {
      assert.match(text, /<c[^>]*r="A1"[^>]*s="1"/);
      assert.match(text, /<c[^>]*r="U2"[^>]*s="3"/);
      assert.match(text, /<c[^>]*r="P2"[^>]*s="2"/);
      assert.match(text, /<c[^>]*r="J2"[^>]*s="4"/);
    }

    const zipEvent = page.waitForEvent('download');
    await page.locator('#downloadDetailButton').click();
    const zipDownload = await zipEvent;
    assert(zipDownload.suggestedFilename().endsWith('.zip'));
    const separateRows = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      return Promise.all(Object.values(zip.files).filter(file => !file.dir).map(async file => {
        const book = XLSX.read(await file.async('uint8array'), { type: 'array' });
        return XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, defval: '' });
      }));
    }, [...await fs.readFile(await zipDownload.path())]);
    assert.equal(separateRows.length, 7);
    for (const rows of separateRows) {
      assert.deepEqual(rows[0].slice(4, 6), ['采购主体', '供应商简称']);
      for (const row of rows.slice(1)) {
        const source = records.find(record => record.code === row[6]);
        assert.equal(row[4], source.purchaseEntity || '手填采购主体');
        assert.equal(row[rows[0].indexOf('生产周期')], String(source.productionCycle));
      }
    }

    await page.locator('[data-filter-button="buyer"]').click();
    await page.locator('[data-filter-key="buyer"][value="徐英"]').check();
    await page.waitForFunction(() => state.filteredRows.length === 1);
    const filtered = await downloadCombined();
    assert.deepEqual(filtered.workbook.SheetNames, ['汇总', '徐英']);
    assert.deepEqual(XLSX.utils.sheet_to_json(filtered.workbook.Sheets.汇总, { header: 1 }), XLSX.utils.sheet_to_json(filtered.workbook.Sheets.徐英, { header: 1 }));
    assert.equal(filtered.workbook.Sheets['徐英'].G2.v, records[23].code);
    await page.locator('#clearFiltersButton').click();
    await page.reload();
    await page.waitForFunction(count => state.filteredRows.length === count, records.length);
    assert.deepEqual(await page.evaluate(() => state.filteredRows.map(row => row.purchaseEntity)), records.map(record => record.purchaseEntity));
    assert.deepEqual(await page.evaluate(() => state.filteredRows.map(row => row.productionCycle)), records.map(record => String(record.productionCycle)));
    assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(), false);
    await page.setViewportSize({ width: 390, height: 844 });
    for (const selector of ['#downloadDetailButton', '#downloadBuyerWorkbookButton']) {
      const bounds = await page.locator(selector).boundingBox();
      assert(bounds.x >= 0 && bounds.x + bounds.width <= 391, `button fits phone: ${selector}`);
    }
    await page.setViewportSize({ width: 1440, height: 1000 });
    await page.goto(process.env.QA_URL || 'http://127.0.0.1:8940/');
    await page.locator('.tool-tab[data-tool="beihuo"]').click();
    const embeddedButton = page.frameLocator('iframe[data-tool="beihuo"]').locator('#downloadBuyerWorkbookButton:not([disabled])');
    await embeddedButton.waitFor();
    const homepageEvent = page.waitForEvent('download');
    await embeddedButton.click();
    const homepageDownload = await homepageEvent;
    const homepageWorkbook = XLSX.read(await fs.readFile(await homepageDownload.path()), { type: 'buffer' });
    assert.equal(homepageWorkbook.SheetNames.length, 8);
    assert.equal(homepageWorkbook.SheetNames[0], '汇总');
    assert.equal(XLSX.utils.decode_range(homepageWorkbook.Sheets.汇总['!ref']).e.r, records.length);
    for (const sheet of Object.values(homepageWorkbook.Sheets)) {
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
      assert.deepEqual(rows[0].slice(4, 6), ['采购主体', '供应商简称']);
      for (const row of rows.slice(1)) {
        const source = records.find(record => record.code === row[6]);
        assert.equal(row[4], source.purchaseEntity);
        assert.equal(row[rows[0].indexOf('生产周期')], String(source.productionCycle));
      }
    }
    assert.equal(homepageWorkbook.SheetNames.slice(1).reduce((count, name) => count + XLSX.utils.decode_range(homepageWorkbook.Sheets[name]['!ref']).e.r, 0), records.length);
    assert.deepEqual(errors, []);
    console.log('PASS four uploads, one XLSX with summary plus seven buyer sheets, 29 rows beyond pagination, blank/invalid/long names, production cycle/manual delivery/remarks/styles/MOQ/reasons, manual entity, filtering, cache restoration, phone buttons and homepage embedded download');
  } finally {
    await browser.close();
  }
})().catch(error => { console.error(error); process.exitCode = 1; });
