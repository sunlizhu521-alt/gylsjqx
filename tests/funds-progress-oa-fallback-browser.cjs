const assert=require('node:assert/strict'),fs=require('node:fs/promises');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixture,set,ID,book,AH,OH}=require('./funds-progress-fixtures.cjs');
(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8994/';
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.goto(base,{waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
  const frame=page.frameLocator('iframe[data-tool="funds"]');await frame.locator('#ledgerFile').waitFor();
  const input=fixture();
  input.applications.book=book('付款申请汇总',[[...AH,'是否已付款','应付时间'],['2026-12-02','合成供应商1','迈德斯特',ID(1),40,'谈判付款-谈判付款表','','2026-12-10']]);
  input.oa.book=book('Sheet0',[[...OH,'业务所属公司'],[ID(1),'合成供应商1',40,'归档抄送','','归档','申请人','[出纳执行]\n同意\n出纳 2026-12-10 16:12:12','浙江迈德斯特医疗器械科技有限公司']]);
  const original=X.utils.aoa_to_sheet([['原备注'],['保留人工内容']]);original.A2.c=[{a:'人工',t:'原批注'}];X.utils.book_append_sheet(input.negotiated.book,original,'原工作表');
  async function upload(role){await frame.locator('#'+role+'File:not([disabled])').waitFor();await frame.locator('#'+role+'File').setInputFiles({name:input[role].name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:Buffer.from(X.write(input[role].book,{type:'buffer',bookType:'xlsx'}))});}
  for(const role of ['ledger','applications','oa','negotiated'])await upload(role);
  const cases=[
   {state:'',wanted:'已付款',summary:'是'},
   {state:'否',wanted:'未付款',summary:'否'},
   {state:'待确认',wanted:'待核对',summary:'待核对'},
   {state:'',oaAmount:100,wanted:'待核对',summary:'待核对'},
   {state:'',opinion:'[出纳执行]\n部分支付40元\n出纳 2026-12-10 16:12:12',wanted:'已付款',summary:'是'},
   {state:'',opinion:'[出纳执行]\n银行退汇40元\n出纳 2026-12-11 10:00:00',wanted:'待核对',summary:'待核对'}
  ];
  for(const scenario of cases){
   set(input,'applications','是否已付款',2,scenario.state);await upload('applications');
   if(scenario.oaAmount)set(input,'oa','付款金额',2,scenario.oaAmount);
   if(scenario.opinion)set(input,'oa','签字意见',2,scenario.opinion);
   await upload('oa');await frame.locator('#analyze:not([disabled])').click();await frame.locator('#download:not([disabled])').waitFor();
   const preview=await frame.locator('#progressPreview tbody tr').first().locator('td').allTextContents();
   assert.equal(preview[C.PROGRESS_HEADERS.indexOf('是否已付款')],scenario.wanted);
   const event=page.waitForEvent('download');await frame.locator('#download').click();const download=await event;
   const out=X.read(await fs.readFile(await download.path()),{type:'buffer',cellNF:true,cellStyles:true});
   const progress=out.Sheets.付款进度整理,rows=X.utils.sheet_to_json(progress,{defval:''});
   assert.equal(rows.length,1);assert.equal(rows[0].是否已付款,scenario.wanted);assert.equal(rows[0].申请付款金额,40);
   assert.equal(progress.G2.t,'n');assert.equal(progress.G2.z,'0.00');assert.equal(progress['!autofilter'].ref,'A1:M2');
   const summary=X.utils.sheet_to_json(out.Sheets['谈判付款付款表付款节奏'],{defval:''});assert.equal(summary[0].是否已付款,scenario.summary);
   assert.equal(out.Sheets.原工作表.A2.v,'保留人工内容');assert.equal(out.Sheets.原工作表.A2.c[0].t,'原批注');
   const paidCell=frame.locator('#progressPreview tbody tr').first().locator('td').nth(12);
   if(scenario.wanted==='已付款'){
    assert.match(await paidCell.getAttribute('title'),/OA归档整笔付款依据|出纳支付依据/);
    assert.equal((progress.M2.s.fgColor.rgb||'').slice(-6),'FF0000');
   }
   const normal=X.utils.sheet_to_json(out.Sheets.正常付款);assert.deepEqual(normal.map(r=>r.本次申请付款金额),[200,300]);
  }
  assert.deepEqual(errors,[]);console.log(JSON.stringify({base,cases:cases.length,previewAndDownload:true,summaryConsistent:true,amountsAndOriginalSheetPreserved:true,errors}));
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
