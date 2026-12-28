const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const root=path.resolve(__dirname,'..'),X=require(path.join(process.env.QA_VENDOR_ROOT||root,'vendor/xlsx.full.min.js'));
const base=new URL(process.env.QA_URL||'https://quarter-budget-review.test/');if(!base.pathname.endsWith('/'))base.pathname+='/';
const appURL=new URL('quarter-budget.html',base).href,people=['李奇','徐英','邢芳芳','操思敏','孙立柱'];
const day=value=>(Date.parse(value+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
const ledgerHeaders=['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清','预估付款时间'];
const scheduleHeaders=['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','申请纸质单日期','是否申请纸质单','是否已付款'];
const budgetHeaders=['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','已支付未支付','分类','跟单员'];
const manualHeaders=['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款时间','备注'];
function book(sheets){const b=X.utils.book_new();for(const [name,rows]of sheets)X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),name);return Buffer.from(X.write(b,{type:'buffer',bookType:'xlsx'}));}
const ledger=rows=>book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?rows:[])]]));
const budget=rows=>book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?rows:[])]]));
const ledgerRow=(supplier,amount,date,oa=supplier)=>[supplier,'迈德斯特',oa,supplier+'货款',amount,date,'否',0,'否',''];
const manualRow=(supplier,amount,date,oa=supplier)=>['正常付款-正常对账表','李奇',supplier,'迈德斯特',oa,supplier+'货款',amount,date,''];
async function context(browser){const ctx=await browser.newContext({acceptDownloads:true});await ctx.route('**/*',route=>{const request=route.request(),url=new URL(request.url());if(url.origin!==base.origin||!['GET','HEAD'].includes(request.method()))return route.abort();if(process.env.QA_URL)return route.continue();const relative=decodeURIComponent(url.pathname).slice(1);if(relative.includes('..'))return route.abort();const file=path.join(root,relative);if(!fs.existsSync(file)||!fs.statSync(file).isFile())return route.fulfill({status:404,body:''});return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});});return ctx;}
async function opened(ctx,errors){const page=await ctx.newPage();page.on('pageerror',e=>errors.push(e.message));await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');return page;}
async function upload(page,role,buffer){const name='review-actions-'+role+'.xlsx';await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer});await page.waitForFunction(({role,name})=>document.getElementById('reference-'+role).textContent.startsWith('已读取：'+name),{role,name});}
async function sources(page,ledgerRows,budgetRows=[]){await upload(page,'negotiated',book([['谈判付款付款表付款节奏',[scheduleHeaders]]]));await upload(page,'ledger',ledger(ledgerRows));await upload(page,'budget',budget(budgetRows));}
const ready=page=>page.locator('#download:not([disabled])').waitFor();
const supplierRow=(page,name)=>page.locator('#preview tbody tr').filter({has:page.locator('td:nth-child(4)').filter({hasText:new RegExp('^'+name+'$')})});
const recordRow=(page,id)=>page.locator('#preview tr[data-record-id="'+id+'"]');
async function reloadReviewedPage(page){
 await page.reload();await page.waitForFunction(()=>window.QuarterBudgetToolReady);
 if(await page.locator('#reuse-dialog').isVisible())await page.locator('#reuse-accept').click();
 await ready(page);await actions(page);
}
async function actions(page){
 assert.equal(await page.locator('#preview [data-action=merge-group]').count(),0,'不显示是否重复判断');assert.equal(await page.locator('#preview select[aria-label$="：是否合并"]').count(),0);
 for(const record of await page.locator('#preview tbody tr').all()){
  const select=record.locator('[data-action=decision]');
  if(!await select.count()){
   assert(await record.getAttribute('data-manual-record-id'),'仅已沿用原决定的手工对比基准可保持只读');assert.match(await record.locator('.confirmed-choice').innerText(),/已沿用对应付款行的剔除确认，无需再次确认/);
   const supplier=await record.locator('td').nth(3).innerText(),original=page.locator('#preview tr[data-record-id][data-excluded="是"]').filter({has:page.locator('td:nth-child(4)').filter({hasText:new RegExp('^'+supplier+'$')})});
   assert(await original.count(),'只读手工基准必须仍能找到可调整的原系统付款行');assert.equal(await original.first().locator('[data-action=decision]').inputValue(),'是');continue;
  }
  assert.equal(await select.count(),1,'每一实际付款或独立手工记录都能直接保留或删除');
  const choices=await select.locator('option').evaluateAll(options=>options.filter(option=>option.value&&!option.disabled).map(option=>[option.value,option.textContent]));
  assert.deepEqual(choices,[['否','保留'],['是','删除（不计入预算）']],'仅提供保留和删除两种业务动作');
 }
 assert(!(await page.locator('#preview .row-action .review-note>summary').allTextContents()).some(text=>/重复/.test(text)),'去掉重复类型提示');
 assert.equal(await page.locator('#preview details.merged-sources [data-action]').count(),0,'已合并来源仅供查看');
}
async function download(page,selector='#download'){const event=page.waitForEvent('download');await page.locator(selector).click();const file=await event,chunks=[],stream=await file.createReadStream();for await(const chunk of stream)chunks.push(chunk);return X.read(Buffer.concat(chunks),{type:'buffer',cellNF:true});}
const details=book=>X.utils.sheet_to_json(book.Sheets.付款汇总明细,{header:1,defval:''});
const active=records=>records.slice(1).filter(row=>row[11]!=='是');
async function assertBudget(page,total,count){const exported=await download(page),records=details(exported);assert.equal(active(records).length,count);assert.equal(active(records).reduce((sum,row)=>sum+Number(row[5]),0),total,'删除记录不计入系统预算');return {exported,records};}
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)}),errors=[];
 try{
  const ctx=await context(browser),page=await opened(ctx,errors);
  await sources(page,[ledgerRow('差异保留',100,day('2026-12-10')),ledgerRow('一致删除',200,day('2026-12-20')),ledgerRow('缺日期保留',300,'')]);
  await upload(page,'manualBudget',book([['Sheet1',[manualHeaders,manualRow('差异保留',110,day('2026-12-10')),manualRow('一致删除',200,day('2026-12-20')),manualRow('手工独有删除',400,day('2026-12-12'))]]]));
  await actions(page);assert(await page.locator('#download').isDisabled());
  const kept=supplierRow(page,'差异保留'),deleted=supplierRow(page,'一致删除'),missing=supplierRow(page,'缺日期保留');
  const deletedId=await deleted.getAttribute('data-record-id'),missingId=await missing.getAttribute('data-record-id');
  await kept.locator('[data-action=decision]').selectOption('否');await deleted.locator('[data-action=decision]').selectOption('是');
  assert.equal(await recordRow(page,deletedId).locator('td').nth(9).innerText(),'0.00');await actions(page);
  await supplierRow(page,'手工独有删除').locator('[data-action=decision]').selectOption('是');assert(await page.locator('#download').isDisabled(),'其他行删除后，保留记录缺日期仍阻止下载');
  await missing.locator('[data-action=decision]').selectOption('否');await missing.locator('[data-action=estimated-payment-date]').fill('2027-01-15');await missing.locator('[data-action=reason]').fill('手动明确次月付款');await missing.locator('[data-action=reason]').dispatchEvent('change');await ready(page);
  const normal=await assertBudget(page,400,2);assert.equal(normal.records.length,5,'删除保留完整核对痕迹');assert.equal(normal.records[0][8],'备注与处理依据');assert.equal(normal.records[0][12],'备注');assert.equal(normal.records.find(row=>row[1]==='一致删除')[11],'是');assert.equal(normal.records.find(row=>row[1]==='手工独有删除')[11],'是');assert.equal(normal.records.find(row=>row[1]==='缺日期保留')[12],'手动明确次月付款');
  await page.locator('#download-monthly').click();await page.locator('#month-download-all').click();const monthly=await download(page,'#month-download-confirm');for(const name of monthly.SheetNames){const records=X.utils.sheet_to_json(monthly.Sheets[name],{header:1,defval:''});assert.equal(records[0][15],'备注与处理依据');assert.equal(records[0][17],'备注');}assert.equal(X.utils.sheet_to_json(monthly.Sheets['2027年1月'],{header:1,defval:''}).find(row=>row[3]==='缺日期保留')[17],'手动明确次月付款');
  await page.waitForFunction(async id=>{const choice=(await QuarterBudgetCache.load()).settings.decisions[id];return choice?.estimatedPaymentDate==='2027-01-15'&&choice.reason==='手动明确次月付款'&&choice.excluded==='否';},missingId);
  await reloadReviewedPage(page);assert.equal(await recordRow(page,missingId).locator('[data-action=estimated-payment-date]').inputValue(),'2027-01-15');assert.equal(await recordRow(page,missingId).locator('[data-action=reason]').inputValue(),'手动明确次月付款');
  await recordRow(page,missingId).locator('[data-action=decision]').selectOption('是');await ready(page);await recordRow(page,missingId).locator('[data-action=decision]').selectOption('否');await ready(page);assert.equal(await recordRow(page,missingId).locator('[data-action=estimated-payment-date]').inputValue(),'2027-01-15','删除后再保留继续使用原人工日期');await assertBudget(page,400,2);await ctx.close();

  const oldContext=await context(browser),old=await opened(oldContext,errors),supplier='旧三来源同款';
  await sources(old,[ledgerRow(supplier,100,'','')],[[day('2026-12-20'),supplier,'迈德斯特',supplier+'货款',100,'未支付','','']]);
  const originalManual=manualRow(supplier,100,day('2026-12-20'),'');originalManual[0]='正常付款-预估付款';await upload(old,'manualBudget',book([['Sheet1',[manualHeaders,originalManual]]]));
  await actions(old);assert.equal(await old.locator('#record-count').innerText(),'3');
  const ids=await old.evaluate(async supplier=>{
   const saved=await QuarterBudgetCache.load(),inputs=Object.fromEntries(Object.entries(saved.files).map(([role,file])=>[role,{filename:file.filename,fingerprint:file.fingerprint,book:XLSX.read(file.bytes,{type:'array'})}]));
   const result=QuarterBudgetCore.build(inputs,{budgetStartMonth:saved.settings.budgetStartMonth}),group=QuarterBudgetCore.duplicateReviewGroups(result).find(group=>group.records.every(record=>record.supplier===supplier));
   if(!group||group.records.length!==3)throw Error('合成旧版本三来源分组不完整');const ids=Object.fromEntries(group.records.map(record=>[record.source.role,record.id]));
   const decisions=QuarterBudgetCore.applyDuplicateReviewDecision(result,{},group.id,'keep:'+ids.ledger);decisions[ids.ledger]={...decisions[ids.ledger],estimatedPaymentDate:'2026-12-15',reason:decisions[ids.ledger].reason+'\n旧人工备注'};
   await QuarterBudgetCache.saveState({...saved.settings,decisions,matches:{}});return ids;
  },supplier);
  await reloadReviewedPage(old);
  assert.equal(await old.locator('#preview tr[data-record-id]').count(),1,'旧合并缓存仍折叠原删除来源');assert.equal(await recordRow(old,ids.ledger).count(),1);assert.equal(await recordRow(old,ids.ledger).locator('details.merged-sources [data-source-record-id]').count(),3);await assertBudget(old,100,1);
  if(process.env.QA_REVIEW_SCREENSHOT){await old.setViewportSize({width:1440,height:1000});await old.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;el.scrollTop=0;});await old.locator('#detail-panel').screenshot({path:process.env.QA_REVIEW_SCREENSHOT});}
  await old.locator('#filter-excluded').selectOption('是');assert.equal(await old.locator('#preview tr[data-record-id]').count(),2);await actions(old);await old.locator('#reset-filters').click();
  await recordRow(old,ids.ledger).locator('[data-action=decision]').selectOption('是');await ready(old);await actions(old);const removed=await assertBudget(old,0,0);assert.equal(removed.records.length,4);assert(removed.records.slice(1).every(row=>row[11]==='是'),'删除旧保留行不能自动恢复其他来源');
  await old.locator('#filter-excluded').selectOption('是');await actions(old);await recordRow(old,ids.budget).locator('[data-action=decision]').selectOption('否');await old.locator('#reset-filters').click();await ready(old);await actions(old);const restored=await assertBudget(old,100,1);assert.match(active(restored.records)[0][8],/review-actions-budget\.xlsx/,'仅恢复本次指定的预算来源');
  assert.equal(await recordRow(old,ids.ledger).getAttribute('data-excluded'),'是');const choices=await old.evaluate(async()=> (await QuarterBudgetCache.load()).settings.decisions);assert.equal(choices[ids.ledger].excluded,'是');assert.equal(choices[ids.manualBudget].excluded,'是');assert.equal(choices[ids.budget].excluded,'否');assert.equal(choices[ids.ledger].estimatedPaymentDate,'2026-12-15');assert.match(choices[ids.ledger].reason,/旧人工备注/);
  await reloadReviewedPage(old);await assertBudget(old,100,1);await oldContext.close();assert.deepEqual(errors,[]);
  console.log(JSON.stringify({status:'PASS',base:appURL,twoActions:true,noDuplicateControl:true,deleteKeepsAudit:true,legacyMergeReadOnly:true,legacyDeleteDoesNotRevive:true,restoreOnlySelectedSource:true,dateGate:true,dateAndReasonPersistence:true,errors}));
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
