const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const XLSX = require('../vendor/xlsx.full.min.js');
const assert = require('node:assert/strict');
(async () => {
 const browser = await chromium.launch({ headless: true, executablePath: '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
 try {
  const page = await browser.newPage();
  await page.goto(process.env.QA_URL || 'http://127.0.0.1:8940/contract.html');
  for (const [price, label] of [[29999.99,'￥29,999.99（＜3万）'],[30000,'￥30,000.00（＝3万）'],[30000.01,'￥30,000.01（＞3万）'],[0,'￥0.00（＜3万）'],['异常','合同总金额：待核对']]) {
   const book = XLSX.utils.book_new();
   XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['序号','物料编码','名称','数量','含税单价'],[1,'TEST001','测试产品',1,price]]),'Sheet1');
   await page.locator('#orderFile').setInputFiles({name:'虚构订单.xls',mimeType:'application/vnd.ms-excel',buffer:Buffer.from(XLSX.write(book,{type:'buffer',bookType:'biff8'}))});
   await page.waitForFunction(expected=>document.querySelector('#fileSummary').textContent.includes(expected),label);
   assert((await page.locator('#fileSummary').innerText()).includes('虚构订单.xls（1行）'));
  }
  const list = [
   '采购订单号,供应商名称,采购组织,物料编码,采购数量,含税单价,价税合计',
   'A1,甲公司,采购主体甲,M1,2,15000,1',
   'B2,甲公司,采购主体乙,M2,1,30000,30000',
   'A1,甲公司,采购主体甲,M3,1,5000,5000',
   'C3,乙公司,采购主体甲,M4,1,0,0',
   'D4,丙公司,采购主体甲,M5,1,异常,500',
  ];
  const upload = async rows => page.locator('#orderFile').setInputFiles({name:'采购清单.csv',mimeType:'text/csv',buffer:Buffer.from(rows.join('\n'))});
  await upload(list);
  await page.waitForSelector('#orderOptions label');
  const labels=page.locator('#orderOptions label');
  assert.equal(await labels.count(),4);
  assert.equal(await page.locator('#orderOptions :checked').count(),0);
  assert.match(await labels.first().innerText(),/甲公司/);
  assert.doesNotMatch(await page.locator('#orderOptions').innerText(),/采购主体/);
  assert.deepEqual(await page.locator('.order-amount').allTextContents(),[
   '合同总金额：￥35,000.00（＞3万）','合同总金额：￥30,000.00（＝3万）','合同总金额：￥0.00（＜3万）','合同总金额：待核对'
  ]);
  await labels.nth(0).locator('input').check();
  await labels.nth(1).locator('input').check();
  assert.match(await page.locator('#fileSummary').innerText(),/￥65,000.00/);
  assert.match(await page.locator('#orderSelectionNote').innerText(),/采购组织/);
  await upload(['单据编号,物料编码,采购数量,价税合计','PO-DERIVED,M1,2,35','PO-ERROR,M2,0,1']);
  await page.waitForSelector('#orderOptions input[value="PO-DERIVED"]');
  assert.deepEqual(await page.locator('.order-amount').allTextContents(),['合同总金额：￥35.00（＜3万）','合同总金额：待核对']);
  console.log('PASS order cards: supplier, individual and combined amounts, three thresholds, derived prices and invalid rows');
 } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1;});
