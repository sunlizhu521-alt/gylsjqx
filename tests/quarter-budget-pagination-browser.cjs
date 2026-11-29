const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = path.resolve(__dirname,'..'), vendorRoot = process.env.QA_VENDOR_ROOT || root;
const X = require(path.join(vendorRoot,'vendor/xlsx.full.min.js'));
const base = new URL(process.env.QA_URL || 'https://quarter-budget.test/');
if (!base.pathname.endsWith('/')) base.pathname += '/';
const appURL = new URL('quarter-budget.html',base).href;
const evidenceDir = process.env.QA_OUT || '/tmp/gylsjqx-quarter-pagination-evidence';
const people = ['李奇','徐英','邢芳芳','操思敏','孙立柱'];
const date = value => (Date.parse(value+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
const ledgerHeaders = ['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清','预估付款时间'];
const scheduleHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','申请纸质单日期','是否申请纸质单','是否已付款'];
const budgetHeaders = ['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','已支付未支付','分类','跟单员'];
const manualHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款时间','备注'];
const supplier = i => '分页供应商'+String(i).padStart(3,'0');
const payments = Array.from({length:45},(_,index)=>({supplier:supplier(index+1),oa:'PAGE'+String(index+1).padStart(3,'0'),amount:1001+index,day:index<40?'2026-12-10':'2027-01-10',summary:'独立付款第'+(index+1)+'笔'}));
function workbook(sheets) {
 const book = X.utils.book_new();
 for (const [name,rows] of sheets) X.utils.book_append_sheet(book,X.utils.aoa_to_sheet(rows),name);
 return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
const files = {
 negotiated:workbook([['谈判付款付款表付款节奏',[scheduleHeaders]]]),
 ledger:workbook(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?payments.map(row=>[row.supplier,'迈德斯特',row.oa,row.summary,row.amount,date(row.day),'否',0,'否','']):[])]])),
 budget:workbook(people.slice(0,4).map(person=>[person,[budgetHeaders]])),
 manualBudget:workbook([['Sheet1',[manualHeaders,...payments.slice(0,40).map(row=>['正常付款-正常对账表','李奇',row.supplier,'迈德斯特',row.oa,row.summary,row.amount+1,date(row.day),'手工基准']),['正常付款-正常对账表','徐英','最后手工独有供应商','迈德斯特','MANUAL999','手工独有付款',99,date('2026-12-20'),'手工独有备注']]]])
};
async function context(browser) {
 const ctx = await browser.newContext({acceptDownloads:true});
 await ctx.route('**/*',route=>{
  const request = route.request(), url = new URL(request.url());
  if (url.origin!==base.origin || !['GET','HEAD'].includes(request.method())) return route.abort();
  if (process.env.QA_URL) return route.continue();
  const relative = decodeURIComponent(url.pathname).slice(1);
  if (relative.includes('..')) return route.abort();
  const local = path.join(root,relative), file = fs.existsSync(local)?local:path.join(vendorRoot,relative);
  if (!fs.existsSync(file) || !fs.statSync(file).isFile()) return route.fulfill({status:404,body:''});
  return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});
 });
 return ctx;
}
async function upload(page,role,name=role+'-pagination.xlsx') {
 await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:files[role]});
 await page.waitForFunction(({role,name})=>document.getElementById('reference-'+role).textContent.startsWith('已读取：'+name),{role,name});
}
const ready = page=>page.locator('#download:not([disabled])').waitFor();
const column = (page,index)=>page.locator('[data-column-filter="'+index+'"]');
const rows = page=>page.locator('#preview tbody tr');
async function pagination(page,current,total,count) {
 const pages = Math.max(1,Math.ceil(total/20));
 assert.equal(await page.locator('#page-select').inputValue(),String(current));
 assert.equal(await page.locator('#page-select option').count(),pages);
 assert.equal(await page.locator('#visible-count').innerText(),String(total),'显示总数是筛选后全部记录数');
 assert.equal(await rows(page).count(),count,'每页最多20行');
 assert.equal(await page.locator('#page-prev').isDisabled(),current===1);
 assert.equal(await page.locator('#page-next').isDisabled(),current===pages);
 const info = await page.locator('#page-info').innerText();
 for (const number of [total,total?(current-1)*20+1:0,total?Math.min(current*20,total):0]) assert(info.includes(String(number)),'分页信息包含范围与总数：'+info);
}
async function download(page,selector='#download') {
 const event = page.waitForEvent('download');await page.locator(selector).click();
 const file = await event, chunks = [], stream = await file.createReadStream();
 for await (const chunk of stream) chunks.push(chunk);
 return X.read(Buffer.concat(chunks),{type:'buffer',cellNF:true});
}
async function layout(page,frame,label,measurements) {
 await frame.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))));
 await frame.waitForFunction(()=>{
  const preview = document.getElementById('preview'), ids = ['page-prev','page-next','page-select','page-info'];
  const host = window.frameElement, offset = host?.getBoundingClientRect().top || 0, limit = host?.ownerDocument.defaultView.innerHeight || innerHeight;
  return preview.clientHeight>80 && ids.every(id=>{const rect=document.getElementById(id).getBoundingClientRect();return offset+rect.top>=0&&offset+rect.bottom<=limit+1;});
 });
 const local = await frame.evaluate(()=>({height:innerHeight,preview:document.getElementById('preview').getBoundingClientRect().toJSON(),pager:document.getElementById('page-next').getBoundingClientRect().toJSON(),scrollWidth:document.documentElement.scrollWidth,width:innerWidth}));
 assert(local.scrollWidth<=local.width+1,'工具页不能整体横向溢出');
 let offset = 0;
 if (frame!==page) offset = (await page.locator('iframe[data-tool="quarter-budget"]').boundingBox()).y;
 assert(offset+local.pager.bottom<=await page.evaluate(()=>innerHeight)+1,'分页按钮必须在浏览器可见高度内');
 measurements.push({label,...local,hostOffset:offset});
 return local.preview.height;
}
(async()=>{
 const browser = await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
 const errors = [], measurements = [];
 try {
  const ctx = await context(browser), page = await ctx.newPage();page.on('pageerror',error=>errors.push(error.message));
  await page.setViewportSize({width:1440,height:1000});await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');
  for (const role of ['negotiated','ledger','budget']) await upload(page,role);
  await ready(page);await pagination(page,1,45,20);assert.equal(await rows(page).first().locator('td').nth(8).innerText(),'2026年12月10日');
  await page.locator('#preview').evaluate(el=>{el.scrollLeft=400;el.scrollTop=250;});
  const horizontal = await page.locator('#preview').evaluate(el=>el.scrollLeft);
  await page.locator('#page-next').click();await pagination(page,2,45,20);
  assert.equal(await page.locator('#preview').evaluate(el=>el.scrollTop),0,'翻页后纵向回到表头');
  assert(Math.abs(await page.locator('#preview').evaluate(el=>el.scrollLeft)-horizontal)<2,'翻页保留横向位置');
  const memoRow = rows(page).first(), memoId = await memoRow.getAttribute('data-record-id');
  await memoRow.locator('[data-action=reason]').fill('第二页人工备注');await memoRow.locator('[data-action=reason]').dispatchEvent('change');await pagination(page,2,45,20);
  await page.locator('#page-next').click();await pagination(page,3,45,5);
  await page.locator('#page-prev').click();assert.equal(await page.locator('tr[data-record-id="'+memoId+'"] [data-action=reason]').inputValue(),'第二页人工备注','返回原页保留人工填写');
  await page.locator('#page-select').selectOption('3');await pagination(page,3,45,5);
  await column(page,3).selectOption({label:supplier(1)});await pagination(page,1,1,1);assert.match(await rows(page).innerText(),/分页供应商001/,'表头候选来自全部记录，可查找当前页之外的供应商');
  await page.locator('#reset-filters').click();await pagination(page,1,45,20);
  await page.locator('#page-select').selectOption('3');await page.locator('#filter-month').selectOption('2027-01');await pagination(page,1,5,5);assert.equal(await rows(page).first().locator('td').nth(8).innerText(),'2027年01月10日');
  await page.locator('#reset-filters').click();await page.locator('#page-select').selectOption('3');
  await upload(page,'ledger','replacement-ledger-pagination.xlsx');await pagination(page,1,45,20);
  await page.locator('#page-select').selectOption('3');await page.locator('#budgetStartMonth').fill('2027-01');await page.locator('#budgetStartMonth').dispatchEvent('change');await pagination(page,1,45,20);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(page,'manualBudget');await pagination(page,1,46,20);assert(await page.locator('#download').isDisabled());
  await page.locator('#filter-month').selectOption('2027-01');await pagination(page,1,5,5);assert(await page.locator('#download').isDisabled(),'筛掉其他页的待确认记录不能解锁下载');
  await page.locator('#reset-filters').click();await page.locator('#filter-result').selectOption('待确认');await pagination(page,1,41,20);
  await page.locator('#page-select').selectOption('3');await pagination(page,3,41,1);
  await rows(page).first().locator('[data-action=decision]').selectOption('否');await pagination(page,2,40,20);assert(await page.locator('#download').isDisabled(),'末页已确认仍需处理其他页');
  for (let remaining=40;remaining>0;remaining--) {
   await rows(page).first().locator('[data-action=decision]').selectOption('否');
   assert.equal(await page.locator('#visible-count').innerText(),String(remaining-1));
   if (remaining>1) assert(await page.locator('#download').isDisabled(),'全部分页待确认处理完成前不可下载');
  }
  await ready(page);await pagination(page,1,0,0);assert(!(await page.locator('#download-monthly').isDisabled()));
  await page.locator('#reset-filters').click();await pagination(page,1,46,20);
  await page.locator('#page-select').selectOption('2');const exportMemoRow=rows(page).first(),exportMemoId=await exportMemoRow.getAttribute('data-record-id'),exportMemoSupplier=await exportMemoRow.locator('td').nth(3).innerText(),exportMemo='第二页核对：保留台账金额，差异已确认';
  await exportMemoRow.locator('[data-action=reason]').fill(exportMemo);await exportMemoRow.locator('[data-action=reason]').dispatchEvent('change');
  await page.locator('#page-next').click();await page.locator('#page-prev').click();assert.equal(await page.locator('tr[data-record-id="'+exportMemoId+'"] [data-action=reason]').inputValue(),exportMemo,'已确认付款的人工备注跨页保留');
  const full = await download(page), fullRows = X.utils.sheet_to_json(full.Sheets.付款汇总明细,{header:1});
  assert.equal(fullRows.length,47,'下载包含全部46笔，不能只导出当前20行');
  assert(fullRows.some(row=>row.includes('最后手工独有供应商')),'确认保留的手工独有付款计入导出');
  assert.equal(fullRows[0][11],'人工确认备注');assert.equal(fullRows.find(row=>row[1]===exportMemoSupplier)[11],'人工确认保留\n'+exportMemo,'完整下载在独立第12列保留人工确认备注');assert.equal(fullRows.slice(1).filter(row=>row[11]).length,41,'41笔明确保留记录有人工确认备注，未作选择的5笔不补造确认');assert(fullRows.slice(1).filter(row=>row[1]!==exportMemoSupplier).every(row=>row[11]==='人工确认保留'||!row[11]));
  await page.locator('#download-monthly').click();await page.locator('#month-download-all').click();
  const monthly = await download(page,'#month-download-confirm');assert.deepEqual(monthly.SheetNames,['2026年12月','2027年1月']);
  assert.equal(X.utils.sheet_to_json(monthly.Sheets['2026年12月'],{header:1}).length,42);assert.equal(X.utils.sheet_to_json(monthly.Sheets['2027年1月'],{header:1}).length,6);
  const monthlyRows=X.utils.sheet_to_json(monthly.Sheets['2026年12月'],{header:1});assert.equal(monthlyRows[0][17],'人工确认备注');assert.equal(monthlyRows.find(row=>row[3]===exportMemoSupplier)[17],'人工确认保留\n'+exportMemo,'按月下载在独立第18列使用同一人工确认备注');
  assert.equal(monthly.Sheets['2026年12月'].I2.t,'n','下载的付款时间保留原生Excel日期值');assert.equal(monthly.Sheets['2026年12月'].I2.w,'2026年12月10日');assert.equal(monthly.Sheets['2027年1月'].I2.w,'2027年01月10日');
  await page.evaluate(()=>scrollTo(0,0));const tall = await layout(page,page,'direct-1000',measurements);
  await page.setViewportSize({width:1440,height:700});const short = await layout(page,page,'direct-700',measurements);assert(tall-short>150,'表格高度跟随可用浏览器高度缩放');
  await page.evaluate(()=>scrollTo(0,80));await layout(page,page,'direct-scrolled',measurements);
  await page.setViewportSize({width:390,height:844});assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1),'手机页面无整体横向溢出');
  await ctx.close();
  const homeContext = await context(browser), home = await homeContext.newPage();home.on('pageerror',error=>errors.push(error.message));
  await home.setViewportSize({width:1440,height:1000});await home.goto(new URL('index.html',base).href,{waitUntil:'networkidle'});await home.locator('[data-tool="quarter-budget"].tool-tab').click();
  const frame = await (await home.locator('iframe[data-tool="quarter-budget"]').elementHandle()).contentFrame();await frame.waitForFunction(()=>window.QuarterBudgetToolReady);
  await frame.locator('#budgetStartMonth').fill('2026-12');await frame.locator('#budgetStartMonth').dispatchEvent('change');
  for (const role of ['negotiated','ledger','budget']) await upload(frame,role);
  fs.mkdirSync(evidenceDir,{recursive:true});
  await ready(frame);await home.evaluate(()=>scrollTo(0,0));const homeTall = await layout(home,frame,'iframe-1000',measurements);await home.screenshot({path:path.join(evidenceDir,'quarter-pagination-1440x1000.png')});
  await home.setViewportSize({width:1440,height:700});const homeShort = await layout(home,frame,'iframe-700',measurements);assert(homeTall-homeShort>150);await home.screenshot({path:path.join(evidenceDir,'quarter-pagination-1440x700.png')});
  await home.evaluate(()=>scrollTo(0,50));await layout(home,frame,'iframe-scrolled',measurements);
  await home.setViewportSize({width:390,height:844});assert(await home.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));assert(await frame.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));await home.locator('iframe[data-tool="quarter-budget"]').scrollIntoViewIfNeeded();await home.screenshot({path:path.join(evidenceDir,'quarter-pagination-mobile.png')});
  await homeContext.close();assert.deepEqual(errors,[]);
  console.log(JSON.stringify({status:'PASS',base:appURL,pageSize20:true,allRowsFiltered:true,choicesAcrossPages:true,globalDownloadGate:true,fullExports:true,responsiveHeight:true,measurements,errors}));
 } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
