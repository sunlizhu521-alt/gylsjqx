const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const X = require('../../vendor/xlsx.full.min.js');
const categories = [['regular', 'file-4'], ['b2b', 'demand-b2b'], ['electronic', 'demand-electronic'], ['parts', 'demand-parts']];
function file(name, rows, sheet = '明细') {
  const book = X.utils.book_new(); X.utils.book_append_sheet(book, X.utils.aoa_to_sheet(rows), sheet);
  return { name, mimeType: 'application/octet-stream', buffer: Buffer.from(X.write(book, { type: 'buffer', bookType: 'xlsx' })) };
}
function channels(name, unique = '英国组') {
  return file(name, [['事业部', '销售分渠道', '运营'], ['海外事业一部', unique, '甲'],
    ['海外事业一部', '欧盟组', '乙'], ['海外事业一部', '美洲部', '乙'], ['海外事业一部', '欧盟组', '乙']]);
}
(async () => {
  const base = process.env.QA_URL || 'http://127.0.0.1:8957/';
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage({ viewport: { width: 1600, height: 1000 }, acceptDownloads: true });
    const errors = []; page.on('pageerror', e => errors.push(e.message));
    await page.goto(base + 'beihuo/index.html');
    const idle = () => page.waitForFunction(() => !libraryPending && !state.loading && !state.dirty);
    const upload = async (slot, source) => {
      await page.locator(`[data-upload="${slot}"]`).setInputFiles(source);
      await page.waitForFunction(({slot, name}) => state.records.get(slot)?.name === name && !libraryPending && !state.loading, {slot, name: source.name});
    };
    const switchTo = async category => { await page.locator(`#category-tab-${category}`).click(); await idle(); };
    await upload('file-1', file('商品.xlsx', [['物料编码', '', 'SKU', '物料名称'], ['A', '', 'SKU-A', '物料甲']]));
    await upload('file-2', file('分工.xlsx', [['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称'], ['A', 'A', '采购甲', '供应商甲']], '产品线明细'));
    await upload('file-3', file('花名册.xlsx', [['姓名', '一级部门'], ['甲', '海外事业一部'], ['乙', '海外事业一部'], ['丙', '海外事业一部'], ['丁', '国内事业部']]));
    await upload('sales-channels', channels('渠道.xlsx'));
    for (const [category, slot] of categories) {
      await switchTo(category);
      assert.equal(await page.locator('[data-upload="sales-channels"]').count(), 1);
      assert.equal(await page.locator('#slotCount').innerText(), '6');
      await upload(slot, file(category + '.xlsx', [['物料编码', '数量', '申请人', '流程号', '要求货好时间', '事业部'],
        ['A', 2, '甲', 'OA-1', '2026-12-10', '旧部门'], ['A', 3, '乙', 'OA-2', '2026-12-11', '旧部门'],
        ['A', 0, '丙', 'OA-3', '2026-12-12', '旧部门'], ['A', 4, '丁', 'OA-4', '2026-12-13', '旧部门']]));
      assert.deepEqual(await page.evaluate(() => state.demandRows.map(r => r.businessUnit)), ['英国组', '海外事业一部', '海外事业一部', '国内事业部']);
      assert.match(await page.locator('#channelWarnings').innerText(), /2 条/);
      await page.getByLabel('乙 销售渠道', {exact:true}).selectOption('欧盟组'); await idle();
      await page.getByLabel('丙 销售渠道', {exact:true}).fill('补录渠道');
      await page.getByLabel('丙 销售渠道', {exact:true}).press('Tab'); await idle();
      assert.equal(await page.locator('#channelWarnings').isHidden(), true, JSON.stringify(await page.evaluate(() => state.demandRows.map(r=>({applicant:r.applicant,businessUnit:r.businessUnit,issue:r.channelIssue,overrides:r.overrides || r.supplierSourceOverrides})))));
      const note = page.locator('[data-b2b-field="supplierRemarks"], [data-supplier-field="supplierRemarks"]').first();
      await note.fill('人工备注-' + category); await note.press('Tab'); await idle();
      const event = page.waitForEvent('download'); await page.locator('#downloadBuyerWorkbookButton').click();
      const book = X.read(await fs.readFile(await (await event).path()), {type:'buffer', cellNF:true});
      assert.deepEqual(book.SheetNames, ['汇总','采购甲']);
      for (const sheet of Object.values(book.Sheets)) {
        const rows = X.utils.sheet_to_json(sheet, {header:1, defval:''}), department = rows[0].indexOf('事业部'), qty = rows[0].indexOf('数量');
        assert.deepEqual(rows.slice(1).map(row=>row[department]), ['英国组','欧盟组','补录渠道','国内事业部']);
        assert.deepEqual(rows.slice(1).map(row=>row[qty]), [2,3,0,4]);
        assert.equal(sheet[X.utils.encode_cell({r:1,c:qty})].z,'0');
      }
    }
    await page.reload(); await idle();
    for (const [category] of categories) {
      await switchTo(category);
      assert.equal(await page.getByLabel('乙 销售渠道', {exact:true}).inputValue(), '欧盟组');
      assert.equal(await page.getByLabel('丙 销售渠道', {exact:true}).inputValue(), '补录渠道');
      assert.equal(await page.evaluate(() => state.demandRows[0].supplierRemarks), '人工备注-' + category);
    }
    await page.locator('[data-upload="sales-channels"]').setInputFiles(file('错误渠道.xlsx', [['运营','部门'],['甲','错误值']]));
    await idle();
    assert.equal(await page.evaluate(() => state.records.get('sales-channels').name), '渠道.xlsx');
    assert.match(await page.locator('#libraryState').innerText(), /原文件保留/);
    await upload('sales-channels', channels('渠道更新.xlsx', '新渠道'));
    for (const [category] of categories) {
      await switchTo(category);
      assert.deepEqual(await page.evaluate(() => state.demandRows.map(r=>r.businessUnit)), ['新渠道','海外事业一部','海外事业一部','国内事业部']);
      assert.equal(await page.evaluate(() => state.demandRows[0].supplierRemarks), '人工备注-' + category);
    }
    await page.locator('[data-delete="sales-channels"]').click(); await idle();
    for (const [category] of categories) {
      await switchTo(category);
      assert.deepEqual(await page.evaluate(() => state.demandRows.map(r=>r.businessUnit)), ['海外事业一部','海外事业一部','海外事业一部','国内事业部']);
    }
    assert.deepEqual(errors, []);
    console.log(JSON.stringify({status:'PASS',base,categories:4,sharedSlot:true,uniqueMatch:true,manualChoices:true,cacheRestore:true,replacementInvalidatesChoices:true,invalidFilePreservesPrevious:true,formalExports:true}));
  } finally { await browser.close(); }
})().catch(e=>{ console.error(e); process.exitCode=1; });
