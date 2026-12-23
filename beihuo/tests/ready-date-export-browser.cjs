// Synthetic uploads exercise all formal export paths; review exports keep their six-column contract.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const X = require('../../vendor/xlsx.full.min.js');

function file(name, rows, sheet = '明细') {
  const book = X.utils.book_new();
  X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheet);
  return { name, mimeType: 'application/octet-stream', buffer: Buffer.from(X.write(book, { type: 'buffer', bookType: 'xlsx' })) };
}
const sorted = rows => rows.map(row => JSON.stringify(row)).sort();

(async () => {
  const base = process.env.QA_URL || 'http://127.0.0.1:8957/';
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage({ viewport: { width: 1500, height: 1000 }, acceptDownloads: true });
    const errors = []; page.on('pageerror', e => errors.push(e.message));
    await page.goto(base + 'beihuo/index.html');
    const exportDate = await page.evaluate(() => getBeijingToday());
    const fixedBase = `DATE(${exportDate.split('-').map(Number).join(',')})`;
    const exportSerial = (Date.parse(exportDate + 'T00:00:00Z') - Date.UTC(1899, 11, 30)) / 86400000;
    const upload = async (slot, source) => {
      await page.locator(`[data-upload="${slot}"]`).setInputFiles(source);
      await page.waitForFunction(({ slot, name }) => state.records.get(slot)?.name === name && !libraryPending && !state.loading, { slot, name: source.name });
    };
    await upload('file-1', file('商品.xlsx', [['物料编码', '', 'SKU', '物料名称'], ['A', '', 'SKU-A', '物料甲'], ['B', '', 'SKU-B', '物料乙']]));
    await upload('file-2', file('分工.xlsx', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量'], ['A', 'A', '采购甲', '供应商甲', 6], ['B', 'B', '采购乙', '供应商乙', 1]], '产品线明细'));
    await upload('file-3', file('花名册.xlsx', [['姓名', '一级部门'], ['运营甲', '事业部甲']]));
    const download = async selector => {
      const event = page.waitForEvent('download'); await page.locator(selector).click();
      const result = await event;
      return { name: result.suggestedFilename(), bytes: await fs.readFile(await result.path()) };
    };
    for (const [category, slot] of [['regular', 'file-4'], ['parts', 'demand-parts'], ['b2b', 'demand-b2b'], ['electronic', 'demand-electronic']]) {
      await page.locator(`#category-tab-${category}`).click();
      await page.waitForFunction(category => state.activeCategory === category && !state.loading, category);
      await upload(slot, file(category + '.xlsx', [
        ['物料编码', '数量', '申请人', '流程号', '采购主体', '要求货好时间', '事业部', '交付天数', '供应商反馈交期'],
        ['A', 2, '运营甲', 'OA-A', '主体甲', '2026-12-01', '来源旧部门', 7, ''],
        ['A', 3, '运营甲', 'OA-A', '主体甲', '2026年12月1日', '来源旧部门', 7, ''],
        ['A', 7, '运营甲', 'OA-A', '主体甲', '2026-12-08', '来源旧部门', 0, ''],
        ['A', 0, '运营甲', 'OA-A', '主体甲', '', '来源旧部门', '', ''],
        ['B', 11, '运营甲', 'OA-B', '主体甲', '2026-12-15', '来源旧部门', 5, '2026-12-25'],
      ]));
      const editor = ['b2b', 'electronic'].includes(category);
      const expected = [
        ...(editor ? [['采购甲', '2026-12-01', 2], ['采购甲', '2026-12-01', 3]] : [['采购甲', '2026-12-01', 5]]),
        ['采购甲', '2026-12-08', 7], ['采购甲', '', 0], ['采购乙', '2026-12-15', 11],
      ];
      await page.waitForFunction(count => !state.dirty && state.demandRows.length === count, expected.length);
      assert.equal(await page.locator('#downloadBuyerWorkbookButton').isEnabled(), true);
      assert.deepEqual(sorted(await page.evaluate(() => state.demandRows.map(r => [r.buyer, r.requiredReadyDate, r.quantityNumber]))), sorted(expected));
      assert.equal(await page.evaluate(() => state.demandRows.every(r => r.businessUnit === '事业部甲')), true);
      const checkSheet = (sheet, expectedRows) => {
        const values = X.utils.sheet_to_json(sheet, { header: 1, defval: '' }), headers = values[0];
        const buyer = headers.indexOf('采购单订单下单人'), date = headers.indexOf('要求货好时间'), qty = headers.indexOf('数量');
        const order = headers.indexOf('供应商反馈交期') + 1;
        assert.equal(headers[order], '采购单订单号', category);
        assert.equal(sheet[X.utils.encode_cell({ r: 1, c: order })].z, '@');
        assert(buyer >= 0 && date >= 0 && qty >= 0, category + ': missing formal export column');
        assert.deepEqual(sorted(values.slice(1).map(row => [row[buyer], row[date], row[qty]])), sorted(expectedRows));
        assert(values.slice(1).every(row => row[headers.indexOf('事业部')] === '事业部甲'), category + ': roster department must take priority');
        assert.equal((sheet['!merges'] || []).length, 0, 'dates must remain individual cells');
        values.slice(1).forEach((row, i) => {
          assert(!String(row[date]).includes('、'));
          assert.equal(sheet[X.utils.encode_cell({ r: i + 1, c: qty })].z, '0');
          const daysCol = headers.indexOf('交付天数'), feedbackCol = headers.indexOf('供应商反馈交期');
          assert.equal(X.utils.encode_col(daysCol), { regular: 'L', parts: 'L', b2b: 'M', electronic: 'O' }[category]);
          const feedback = sheet[X.utils.encode_cell({ r: i + 1, c: feedbackCol })];
          assert.equal(feedback.z, 'yyyy"年"mm"月"dd"日"');
          if (row[buyer] === '采购乙') {
            assert.equal(feedback.f, undefined, 'source date must remain fixed');
            assert.equal(feedback.t, 'n');
            assert.equal(X.utils.format_cell(feedback), '2026年12月25日');
          } else {
            const daysAddress = X.utils.encode_cell({ r: i + 1, c: daysCol });
            assert(feedback.f.includes(fixedBase + '+' + daysAddress));
            assert.doesNotMatch(feedback.f, /TODAY|TEXT|!/);
            assert.equal(feedback.v, row[daysCol] === '' ? '' : exportSerial + row[daysCol]);
            if (row[daysCol] !== '') {
              assert.equal(feedback.t, 'n');
              assert.match(X.utils.format_cell(feedback), /^\d{4}年\d{2}月\d{2}日$/);
            }
          }
        });
      };
      const combined = await download('#downloadBuyerWorkbookButton');
      const xml = await page.evaluate(async bytes => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes));
        return { workbook: await zip.file('xl/workbook.xml').async('string'), styles: await zip.file('xl/styles.xml').async('string') };
      }, [...combined.bytes]);
      assert.match(xml.workbook, /<calcPr[^>]*calcMode="auto"[^>]*fullCalcOnLoad="1"/);
      assert.match(xml.styles, /formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;"/);
      const book = X.read(combined.bytes, { type: 'buffer', cellNF: true });
      assert.deepEqual(book.SheetNames, ['汇总']);
      assert.equal(combined.name, `${exportDate}-合并-${{ regular: '常规备货', parts: '配件需求', b2b: '2B订单', electronic: '电控部门订单' }[category]}+运营甲.xlsx`);
      checkSheet(book.Sheets['汇总'], expected);
      const zip = await download('#downloadDetailButton'); assert.match(zip.name, /\.zip$/);
      const files = await page.evaluate(async bytes => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes));
        return Promise.all(Object.values(zip.files).filter(f => !f.dir).map(async f => Array.from(await f.async('uint8array'))));
      }, [...zip.bytes]);
      assert.equal(files.length, 2);
      for (const bytes of files) {
        const book = X.read(Buffer.from(bytes), { type: 'buffer', cellNF: true }), sheet = book.Sheets[book.SheetNames[0]];
        const values = X.utils.sheet_to_json(sheet, { header: 1, defval: '' });
        const buyer = values[1][values[0].indexOf('采购单订单下单人')];
        checkSheet(sheet, expected.filter(row => row[0] === buyer));
      }
    }
    assert.deepEqual(errors, []);
    console.log(JSON.stringify({ status: 'PASS', base, categories: 4, rosterDepartmentPriority: true, formalDateColumn: true, separateDates: true, sameDateSum: true, blankAndZeroPreserved: true, buyerZipAndCombinedWorkbook: true, noMergedCells: true, fixedDownloadDateFormula: true, nativeChineseDates: true, sourceDatePreserved: true, automaticRecalculation: true }));
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
