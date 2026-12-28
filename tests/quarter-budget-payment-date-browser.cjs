const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = path.resolve(__dirname,'..'), vendorRoot = process.env.QA_VENDOR_ROOT || root;
const X = require(path.join(vendorRoot,'vendor/xlsx.full.min.js'));
const base = new URL(process.env.QA_URL || 'https://quarter-budget-date.test/');
if (!base.pathname.endsWith('/')) base.pathname += '/';
const appURL = new URL('quarter-budget.html',base).href;
const people = ['李奇','徐英','邢芳芳','操思敏','孙立柱'];
const date = value => (Date.parse(value+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
const ledgerHeaders = ['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清','预估付款时间'];
const scheduleHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','申请纸质单日期','是否申请纸质单','是否已付款'];
const budgetHeaders = ['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','已支付未支付','分类','跟单员'];
const manualHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款时间','备注'];
function workbook(sheets) {
 const book=X.utils.book_new();for(const [name,rows] of sheets)X.utils.book_append_sheet(book,X.utils.aoa_to_sheet(rows),name);
 return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
const ledger = rows => workbook(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?rows:[])]]));
const ledgerRow = (name,amount,day,oa=name) => [name,'迈德斯特',oa,name+'货款',amount,day,'否',0,'否',''];
const manualRow = (name,amount,day,oa=name) => ['正常付款-正常对账表','李奇',name,'迈德斯特',oa,name+'货款',amount,day,''];
const negotiated = workbook([['谈判付款付款表付款节奏',[scheduleHeaders]]]);
const budget = workbook(people.slice(0,4).map(person=>[person,[budgetHeaders]]));
async function context(browser) {
 const ctx=await browser.newContext({acceptDownloads:true});
 await ctx.route('**/*',route=>{
  const request=route.request(),url=new URL(request.url());
  if(url.origin!==base.origin||!['GET','HEAD'].includes(request.method()))return route.abort();
  if(process.env.QA_URL)return route.continue();
  const relative=decodeURIComponent(url.pathname).slice(1);if(relative.includes('..'))return route.abort();
  const local=path.join(root,relative),file=fs.existsSync(local)?local:path.join(vendorRoot,relative);
  if(!fs.existsSync(file)||!fs.statSync(file).isFile())return route.fulfill({status:404,body:''});
  return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});
 });
 return ctx;
}
async function opened(ctx,errors) {
 const page=await ctx.newPage();page.on('pageerror',e=>errors.push(e.message));await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);
 await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');return page;
}
async function upload(page,role,bytes) {
 const name='payment-date-'+role+'.xlsx';await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:bytes});
 await page.waitForFunction(({role,name})=>document.getElementById('reference-'+role).textContent.startsWith('已读取：'+name),{role,name});
}
async function sources(page,rows) {await upload(page,'negotiated',negotiated);await upload(page,'ledger',ledger(rows));await upload(page,'budget',budget);}
const ready = page=>page.locator('#download:not([disabled])').waitFor();
const row = (page,name)=>page.locator('#preview tbody tr').filter({has:page.locator('td:nth-child(4)').filter({hasText:new RegExp('^'+name+'$')})});
const dateInput = record=>record.locator('[data-action=estimated-payment-date]');
async function showRow(page,name) {
 await page.locator('#reset-filters').click();
 const record=row(page,name),next=page.locator('#page-next');
 while(!await record.count() && await next.isEnabled())await next.click();
 assert.equal(await record.count(),1);return record;
}
async function fillDate(record,value) {const input=dateInput(record);assert.equal(await input.getAttribute('type'),'date');await input.fill(value);}
async function pending(page,count) {
 await page.locator('#reset-filters').click();
 await page.locator('#filter-result').selectOption('待确认');
 assert.equal(await page.locator('#visible-count').innerText(),String(count));
 await page.locator('#reset-filters').click();
}
async function download(page,selector='#download') {
 const event=page.waitForEvent('download');await page.locator(selector).click();const file=await event,chunks=[],stream=await file.createReadStream();
 for await(const chunk of stream)chunks.push(chunk);return X.read(Buffer.concat(chunks),{type:'buffer',cellNF:true});
}
async function downloadMonth(page,key) {await page.locator('#download-monthly').click();await page.locator('#month-download-none').click();await page.locator('#month-download-options input[value="'+key+'"]').check();return download(page,'#month-download-confirm');}
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)}),errors=[];
 try {
  const ctx=await context(browser),page=await opened(ctx,errors);
  const accurate=Array.from({length:20},(_,i)=>ledgerRow('准确日期'+String(i+1).padStart(2,'0'),100+i,date('2026-12-10'),'DATE'+(i+1)));
  await sources(page,[...accurate,ledgerRow('空白日期',121,''),ledgerRow('仅月份日期',122,'2026年12月'),ledgerRow('异常日期',123,'2026-02-30'),ledgerRow('免填剔除',124,'')]);
  assert.equal(await page.locator('#record-count').innerText(),'24');assert.equal(await page.locator('#preview tbody tr').count(),20);assert.equal(await page.locator('#preview [data-action=estimated-payment-date]').count(),0,'准确来源日期不显示补录输入');
  assert(await page.locator('#download').isDisabled(),'其他分页缺日期也阻止完整下载');assert(await page.locator('#download-monthly').isEnabled(),'有日期未补填仍可按月下载');
  const undated=await downloadMonth(page,'@undated');
  assert.deepEqual(undated.SheetNames,['月份待核对']);
  const undatedSheet=undated.Sheets['月份待核对'],undatedRows=X.utils.sheet_to_json(undatedSheet,{header:1,defval:''});
  const blankIndexDraft=undatedRows.findIndex(r=>r[3]==='空白日期');
  assert(blankIndexDraft>0);assert.equal(undatedRows[blankIndexDraft][8],'','不补造空白日期');
  assert.match(undatedRows[blankIndexDraft][16],/预计付款日期待补填/);
  assert.equal(undatedSheet['H'+(blankIndexDraft+1)].v,121);assert.equal(undatedSheet['H'+(blankIndexDraft+1)].z,'0.00');
  assert(await page.locator('#download').isDisabled(),'导出待补日期的记录不解除完整下载校验');
  await page.locator('#page-select').selectOption('2');assert.equal(await page.locator('#preview [data-action=estimated-payment-date]').count(),4);await pending(page,4);
  await page.locator('#filter-result').selectOption('待确认');await row(page,'免填剔除').locator('[data-action=decision]').selectOption('是');assert.equal(await page.locator('#visible-count').innerText(),'3','剔除记录免填日期');
  const excluded=await showRow(page,'免填剔除');assert.equal(await dateInput(excluded).count(),0);
  await page.locator('#reset-filters').click();await page.locator('#filter-result').selectOption('待确认');
  if(process.env.QA_DATE_SCREENSHOT){await page.setViewportSize({width:1440,height:1000});await page.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;el.scrollTop=0;});await page.locator('#detail-panel').screenshot({path:process.env.QA_DATE_SCREENSHOT});}
  await fillDate(row(page,'空白日期'),'2027-01-05');assert.equal(await page.locator('#visible-count').innerText(),'2');
  await fillDate(row(page,'仅月份日期'),'2026-12-31');assert.equal(await page.locator('#visible-count').innerText(),'1');
  await fillDate(row(page,'异常日期'),'2026-12-18');await ready(page);assert.equal(await page.locator('#visible-count').innerText(),'0');
  let blank=await showRow(page,'空白日期');assert.equal(await blank.locator('td').nth(0).innerText(),'2027年1月');assert.equal(await blank.locator('td').nth(8).innerText(),'2027年01月05日');
  await fillDate(blank,'');assert(await page.locator('#download').isDisabled(),'清空人工日期重新阻止完整下载');await pending(page,1);blank=await showRow(page,'空白日期');await fillDate(blank,'2027-01-05');await ready(page);
  await blank.locator('[data-action=reason]').fill('日期已与供应商核实');await blank.locator('[data-action=reason]').dispatchEvent('change');await blank.locator('[data-action=decision]').selectOption('否');
  assert.equal(await dateInput(blank).inputValue(),'2027-01-05','保留选择和备注不抹掉人工日期');const blankId=await blank.getAttribute('data-record-id');
  await page.waitForFunction(async id=>{const d=(await QuarterBudgetCache.load()).settings.decisions[id];return d?.estimatedPaymentDate==='2027-01-05'&&d.reason==='日期已与供应商核实'&&d.excluded==='否';},blankId);
  await page.reload();await page.waitForFunction(()=>window.QuarterBudgetToolReady);
  if(await page.locator('#reuse-dialog').isVisible())await page.locator('#reuse-accept').click();
  await ready(page);blank=await showRow(page,'空白日期');assert.equal(await dateInput(blank).inputValue(),'2027-01-05');assert.equal(await blank.locator('[data-action=reason]').inputValue(),'日期已与供应商核实');
  const full=await download(page),details=X.utils.sheet_to_json(full.Sheets.付款汇总明细,{header:1,defval:''}),blankIndex=details.findIndex(record=>record[1]==='空白日期');
  assert.equal(details[0].length,13);assert.equal(details[0][6],'付款时间');assert.equal(details[0][12],'备注');assert.equal(full.Sheets.付款汇总明细['G'+(blankIndex+1)].t,'n');assert.equal(full.Sheets.付款汇总明细['G'+(blankIndex+1)].w,'2027年01月05日');assert.equal(details[blankIndex][12],'日期已与供应商核实');
  const january=await downloadMonth(page,'2027-01');assert.deepEqual(january.SheetNames,['2027年1月']);const januaryRows=X.utils.sheet_to_json(january.Sheets['2027年1月'],{header:1,defval:''});assert.equal(januaryRows.length,2);assert.equal(januaryRows[1][3],'空白日期');assert.equal(januaryRows[0].length,18);assert.equal(january.Sheets['2027年1月'].I2.w,'2027年01月05日');
  await ctx.close();

  const manualContext=await context(browser),manual=await opened(manualContext,errors);
  await sources(manual,[ledgerRow('金额差异待补日',100,'2026年12月','DIFF01'),ledgerRow('源有日期一致',200,date('2026-12-10'),'SAME01')]);
  await upload(manual,'manualBudget',workbook([['Sheet1',[manualHeaders,manualRow('金额差异待补日',110,'2026年12月','DIFF01'),manualRow('源有日期一致',200,date('2026-12-10'),'SAME01'),manualRow('仅手工缺日期',300,'2026年12月','ONLY01')]]]));
  assert.equal(await dateInput(row(manual,'源有日期一致')).count(),0);assert.equal(await dateInput(row(manual,'仅手工缺日期')).count(),1,'手工独有提供日期输入，便于确认保留时一起补录');
  await fillDate(row(manual,'仅手工缺日期'),'2027-02-08');assert.equal(await manual.locator('#record-count').innerText(),'2','仅填日期不能将手工记录纳入系统');await fillDate(row(manual,'仅手工缺日期'),'');
  const diff=row(manual,'金额差异待补日');assert.equal(await diff.locator('td').nth(12).innerText(),'金额差异');await fillDate(diff,'2026-12-20');assert.equal(await diff.locator('[data-action=decision]').inputValue(),'','填日期不能替代金额差异确认');assert(await manual.locator('#download').isDisabled());
  await diff.locator('[data-action=decision]').selectOption('否');await pending(manual,1);
  let only=row(manual,'仅手工缺日期');await only.locator('[data-action=decision]').selectOption('否');only=manual.locator('#preview tr[data-record-id]').filter({has:manual.locator('td:nth-child(4)').filter({hasText:/^仅手工缺日期$/})});assert(await manual.locator('#download').isDisabled(),'手工独有保留后仍须补准确付款日期');assert.equal(await dateInput(only).count(),1);
  await fillDate(only,'2027-02-08');await ready(manual);assert.equal(await only.locator('td').nth(0).innerText(),'2027年2月');assert.equal(await only.locator('td').nth(8).innerText(),'2027年02月08日');assert.equal(await only.locator('[data-action=decision]').inputValue(),'否');
  await fillDate(only,'');assert(await manual.locator('#download').isDisabled());await fillDate(only,'2027-02-08');await ready(manual);
  const february=await downloadMonth(manual,'2027-02');assert.deepEqual(february.SheetNames,['2027年2月']);const februaryRows=X.utils.sheet_to_json(february.Sheets['2027年2月'],{header:1,defval:''});assert.equal(februaryRows.length,2);assert.equal(februaryRows[1][3],'仅手工缺日期');assert.equal(february.Sheets['2027年2月'].I2.w,'2027年02月08日');
  await manualContext.close();
  const forecastContext=await context(browser),forecast=await opened(forecastContext,errors);await sources(forecast,[]);
  const forecastSource=manualRow('手工预估跨月',500,'2026年12月','FORECAST01');forecastSource[0]='正常付款-预估付款';await upload(forecast,'manualBudget',workbook([['Sheet1',[manualHeaders,forecastSource]]]));
  assert.equal(await forecast.locator('#record-count').innerText(),'1');const forecastSystem=forecast.locator('#preview tr[data-record-id]');await fillDate(forecastSystem,'2027-01-15');assert(await forecast.locator('#download').isDisabled(),'手工预估补日期移月不自动确认原月差异');
  const forecastBasis=forecast.locator('#preview tr[data-manual-record-id]');assert.equal(await forecastBasis.count(),1);assert.equal(await dateInput(forecastBasis).count(),0,'原月手工基准不重复显示日期输入');assert.equal(await dateInput(forecastSystem).inputValue(),'2027-01-15');assert.equal(await forecastBasis.locator('[data-action=decision]').count(),1,'原月手工基准保留差异确认入口');
  await forecast.locator('#filter-result').selectOption('待确认');assert.equal(await forecast.locator('#visible-count').innerText(),'1');await forecastBasis.locator('[data-action=decision]').selectOption('否');await ready(forecast);assert.equal(await forecast.locator('#visible-count').innerText(),'0');
  const forecastDownload=await download(forecast),forecastDetails=X.utils.sheet_to_json(forecastDownload.Sheets.付款汇总明细,{header:1,defval:''});assert.equal(forecastDetails.length,2,'手工预估跨月确认后系统仍只有一笔');assert.equal(forecastDetails[1][5],500);assert.equal(forecastDownload.Sheets.付款汇总明细.G2.w,'2027年01月15日');
  await forecastContext.close();assert.deepEqual(errors,[]);
  console.log(JSON.stringify({status:'PASS',base:appURL,missingDateGate:true,unconfirmedMonthlyDownload:true,accurateSourcePreserved:true,excludedExempt:true,allPagesGate:true,pendingFilters:true,manualDate:true,amountConfirmationSeparate:true,cacheRestore:true,clearRestoresGate:true,monthAlignedExport:true,manualForecastMonthReview:true,fullDateColumn:true,errors}));
 } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
