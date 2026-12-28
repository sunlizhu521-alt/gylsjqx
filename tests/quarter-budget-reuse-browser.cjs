const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = path.resolve(__dirname,'..'), vendorRoot = process.env.QA_VENDOR_ROOT || root;
const X = require(path.join(vendorRoot,'vendor/xlsx.full.min.js'));
const base = new URL(process.env.QA_URL || 'https://quarter-budget-reuse.test/');
if (!base.pathname.endsWith('/') && !base.pathname.endsWith('.html')) base.pathname += '/';
const appURL = new URL('quarter-budget.html',base).href;

async function upload(page,role,sheet,rows,name=role+'.xlsx') {
 const book=X.utils.book_new();
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet(rows),sheet);
 const buffer=Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
 await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer});
 await page.waitForFunction(({role,name})=>!document.getElementById(role+'File').value&&document.getElementById('reference-'+role).textContent.startsWith('已读取：'+name),{role,name});
}
const headers=['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清'];
const row=(supplier,oa,amount,day='2026-12-10')=>[supplier,'迈德斯特',oa,'货款',amount,day,'否',0,'否'];
const original=[headers,row('保留甲','OLD1',100.1,''),row('删除乙','OLD2',20),row('重复丙','OLD3',30),
 row('冲突丁','OLD4',40),row('冲突丁','OLD5',40),row('币种戊','OLD6','$50.00')];
const replacement=[headers,row('币种戊','NEW6',50),row('冲突丁','NEW4',40),row('重复丙','NEW3',30),row('重复丙','NEW5',30),
 row('保留甲','NEW1',100.1,''),row('删除乙','NEW2',20),row('删除乙','NEW7',20.01)];

(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
 try {
  const ctx=await browser.newContext(),errors=[];
  await ctx.route('**/*',route=>{
   const req=route.request(),url=new URL(req.url());
   if(url.origin!==base.origin||!['GET','HEAD'].includes(req.method()))return route.abort();
   if(process.env.QA_URL)return route.continue();
   const relative=decodeURIComponent(url.pathname).slice(1);
   if(relative.includes('..'))return route.abort();
   const local=path.join(root,relative),file=fs.existsSync(local)?local:path.join(vendorRoot,relative);
   return fs.existsSync(file)&&fs.statSync(file).isFile()?route.fulfill({path:file}):route.fulfill({status:404,body:''});
  });
  const page=await ctx.newPage();page.on('pageerror',e=>errors.push(e.message));
  const reload=async()=>{await page.reload();await page.waitForFunction(()=>window.QuarterBudgetToolReady);};
  const saved=count=>page.waitForFunction(async count=>Object.values((await QuarterBudgetCache.loadState()).decisions).filter(d=>d.excluded).length===count,count);
  const control=(oa,action='decision')=>page.locator('#preview tr[data-record-id]').filter({has:page.locator('td:nth-child(6)',{hasText:oa})}).locator('[data-action="'+action+'"]');
  const dialog=page.locator('#reuse-dialog'),check=oa=>dialog.locator('label').filter({hasText:oa}).locator('input');
  await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(page,'negotiated','谈判付款付款表付款节奏',[['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期']]);
  await upload(page,'budget','李奇',[['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','分类','跟单员']]);
  await upload(page,'ledger','对账明细-李奇',original);
  await control('OLD1','estimated-payment-date').fill('2026-12-18');
  await control('OLD1','reason').fill('旧表备注');await control('OLD1','reason').dispatchEvent('change');
  await page.waitForFunction(async()=>Object.values((await QuarterBudgetCache.loadState()).decisions).some(d=>d.reason==='旧表备注'&&d.estimatedPaymentDate==='2026-12-18'));
  await reload();assert(await dialog.isHidden(),'仅日期和备注不询问是否沿用');
  const choices=['否','是','否','否','是','是'];
  for(let i=1;i<choices.length;i++)await control('OLD'+(i+1)).selectOption(choices[i]);
  await saved(5);
  // Simulate the pre-history version: one decision exists only on the file snapshot.
  await page.evaluate(async()=>{
   const cache=window.QuarterBudgetCache,state=await cache.loadState();
   const id=Object.keys(state.decisions).find(k=>state.decisions[k].reason==='旧表备注');
   await cache.updateChoices(state,{decisions:{[id]:{...state.decisions[id],excluded:'否'}}});
  });
  await saved(6);await reload();assert(await dialog.isVisible());assert.equal(await dialog.locator('input:checked').count(),6);
  await page.keyboard.press('Escape');assert(await dialog.isVisible(),'Esc 不会丢弃上次选择');
  await page.locator('#reuse-accept').click();
  for(const [i,value] of choices.entries())assert.equal(await control('OLD'+(i+1)).inputValue(),value);
  assert.equal(await control('OLD1','reason').inputValue(),'旧表备注');
  assert.equal(await control('OLD1','estimated-payment-date').inputValue(),'2026-12-18');

  await upload(page,'ledger','对账明细-李奇',replacement,'新版台账.xlsx');
  assert(await dialog.isHidden());assert(await page.locator('#reuse-banner').isVisible());
  assert.equal(await control('NEW2').inputValue(),'','替换文件不自动执行上次删除');
  await page.locator('#reuse-open').click();
  assert.equal(await dialog.locator('input').count(),5);
  assert(await check('NEW1').isChecked()&&await check('NEW2').isChecked(),'供应商和原币金额相同，行号、OA 变化仍提醒');
  for(const oa of ['NEW3','NEW5'])assert(await check(oa).isEnabled()&&!await check(oa).isChecked(),'同额多笔需逐笔勾选');
  assert(await check('NEW4').isDisabled()&&!await check('NEW4').isChecked(),'冲突历史不可沿用');
  assert.equal(await check('NEW6').count(),0,'美元历史不能套用到人民币');assert.equal(await check('NEW7').count(),0,'金额差一分不匹配');
  await check('NEW3').check();await page.locator('#reuse-accept').click();await saved(3);
  assert.equal(await control('NEW1').inputValue(),'否');assert.equal(await control('NEW2').inputValue(),'是');
  assert.equal(await control('NEW3').inputValue(),'否');assert.equal(await control('NEW5').inputValue(),'');
  assert.equal(await control('NEW1','reason').inputValue(),'');assert.equal(await control('NEW1','estimated-payment-date').inputValue(),'');
  await reload();assert(await dialog.isVisible());await page.locator('#reuse-decline').click();await saved(0);
  assert(await page.locator('#preview [data-action=decision]').evaluateAll(items=>items.length===7&&items.every(el=>!el.value)));
  await page.locator('#clear-cache').click();await page.locator('#cache-status').filter({hasText:'已清空'}).waitFor();
  await reload();assert(await dialog.isHidden());assert(await page.locator('#result').isHidden());
  assert.equal(await page.evaluate(async()=>(await QuarterBudgetCache.loadReviews()).size),0,'清空文件同步清空核对历史');
  assert.deepEqual(errors,[]);console.log(JSON.stringify({status:'PASS',base:appURL,refreshChoices:true,replacementSuggestions:true,currencyIsolation:true,clearHistory:true}));
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
