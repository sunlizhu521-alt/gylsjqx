const assert=require('node:assert/strict'),fs=require('node:fs/promises');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),{fixtures}=require('./funds-fixtures.cjs');

(async()=>{
 const data=await fixtures(),base=process.env.QA_URL||'http://127.0.0.1:8940/';
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage({acceptDownloads:true}),errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.route(url=>url.pathname.endsWith('/funds.html')&&!url.searchParams.has('v'),r=>r.fulfill({contentType:'text/html',body:'<p>旧页面</p>'}));
  await page.clock.setFixedTime(new Date('2026-10-27T00:00:00Z'));
  await page.goto(base,{waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
  let frame=page.frameLocator('iframe[data-tool="funds"]');await frame.locator('#ledgerFile:not([disabled])').waitFor();
  assert.match(await page.locator('iframe[data-tool="funds"]').getAttribute('src'),/[?&]v=/,'首页传入版本号，避免旧工具页面缓存');
  const upload=async(kind,bytes=data[kind],name=kind+'.xlsx')=>frame.locator('#'+kind+'File').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:bytes});
  const confirmSummaryHeader=async()=>{
   await frame.locator('#negotiatedPreview').waitFor();
   const choice=frame.locator('[data-issue-id^="summary-classification-header:"] [data-decision]');
   if(await choice.count()&&await choice.inputValue()!=='keep')await choice.selectOption('keep');
  };
  const ready=async()=>{await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();await frame.locator('#download:not([disabled])').waitFor({timeout:60000});};
  const downloaded=async()=>{const event=page.waitForEvent('download');await frame.locator('#download').click();const d=await event;return X.read(await fs.readFile(await d.path()),{cellNF:true,cellStyles:true});};
  const negotiatedRow=book=>X.utils.sheet_to_json(book.Sheets.谈判付款)[0];
  const oaVersion=label=>{const b=X.read(data.oa);for(const row of X.utils.sheet_to_json(b.Sheets.Sheet0,{header:1}).keys())if(row)b.Sheets.Sheet0['B'+(row+1)]={t:'s',v:label};return Buffer.from(X.write(b,{type:'buffer',bookType:'xlsx'}));};
  for(const kind of ['ledger','applications','oa','negotiated'])await upload(kind);
  await frame.locator('#negotiatedSheet').selectOption(data.sheetName);await ready();
  const initialInfo={};for(const kind of ['ledger','applications','oa','negotiated']){initialInfo[kind]=await frame.locator('#'+kind+'Info').textContent();assert.match(initialInfo[kind],new RegExp('^'+kind+'\\.xlsx\\n引用时间：'));assert.match(initialInfo[kind],/08:00:00/);}
  const initialPreview=await frame.locator('#normalPreview').innerText();
  await page.locator('.tool-tab[data-tool="payment"]').click();await page.locator('.tool-tab[data-tool="funds"]').click();
  assert.equal(await frame.locator('#normalPreview').innerText(),initialPreview,'切换工具保留本次内存结果');

  await page.clock.setFixedTime(new Date('2026-10-27T01:00:00Z'));
  await upload('oa',oaVersion('最新文件节点'));
  await frame.locator('#oaInfo').filter({hasText:'09:00:00'}).waitFor();
  assert(await frame.locator('#results').isHidden());assert(await frame.locator('#download').isDisabled(),'同名新文件先清除旧导出');
  for(const kind of ['ledger','applications','negotiated'])assert.equal(await frame.locator('#'+kind+'Info').textContent(),initialInfo[kind],'引用时间不能串到其他文件角色');
  await ready();assert.match(await frame.locator('#normalPreview').innerText(),/最新文件节点/);
  let saved=await downloaded();assert(X.utils.sheet_to_json(saved.Sheets.正常付款).every(row=>row['当前节点']==='最新文件节点'),'导出读取同名文件的新内容');

  // Simulate both browser behaviors after an external save without changing file identity or size.
  const simulateSave=(kind,unreadable=false)=>frame.locator('#'+kind+'File').evaluate((input,unreadable)=>{
   const file=input.files[0],read=file.arrayBuffer.bind(file);
   file.arrayBuffer=async()=>{
    if(unreadable)throw new DOMException('File changed','NotReadableError');
    const bytes=await read();new Uint8Array(bytes)[bytes.byteLength-1]^=1;return bytes;
   };
  },unreadable);
  const expectStale=async(kind,action,reason)=>{
   const version=await frame.locator('#filenameHint').innerText();
   await frame.locator('#'+action).click();
   await frame.locator('#'+kind+'Info.file-error').filter({hasText:reason}).waitFor();
   assert.match(await frame.locator('#status').innerText(),/请重新选择最新文件/);
   assert.equal(await frame.locator('#'+kind+'File').evaluate(input=>input.files.length),0);
   assert(await frame.locator('#results').isHidden());assert(await frame.locator('#download').isDisabled());
   assert(await frame.locator('#analyze').isDisabled());
   assert.equal(await frame.locator('#filenameHint').innerText(),version);
  };
  assert.match(initialInfo.applications,/文件修改时间：.*\n未找到“是否已付款”列/);
  await simulateSave('applications');
  await expectStale('applications','analyze','applications.xlsx」内容已变化');
  const updated=X.read(data.applications);
  X.utils.sheet_add_aoa(updated.Sheets.付款申请汇总,[['是否已付款'],['已付款'],[46384],['否']],{origin:'K1'});
  await upload('applications',Buffer.from(X.write(updated,{type:'buffer',bookType:'xlsx'})));
  await frame.locator('#applicationsInfo').filter({hasText:'已填付款日期或已付款标记 2 条，空白 4 条'}).waitFor();
  await ready();
  await simulateSave('oa',true);
  const blockedDownloads=[];const recordDownload=d=>blockedDownloads.push(d);
  page.on('download',recordDownload);
  await expectStale('oa','download','oa.xlsx」无法重新读取');
  assert.equal(blockedDownloads.length,0);page.off('download',recordDownload);
  await upload('applications');await upload('oa');await ready();

  await frame.locator('body').evaluate(()=>{
   const original=File.prototype.arrayBuffer;window.__releaseOldRead=null;window.__delayNextRead=true;
   File.prototype.arrayBuffer=function(){const p=original.call(this);if(window.__delayNextRead){window.__delayNextRead=false;return new Promise(resolve=>{window.__releaseOldRead=()=>p.then(resolve);});}return p;};
  });
  await upload('oa',oaVersion('迟到的旧文件'));
  assert(await frame.locator('#analyze').isDisabled(),'读取未完成不能使用旧输入分析');
  await upload('oa',oaVersion('最后上传的文件'));
  await frame.locator('#analyze:not([disabled])').waitFor();
  await frame.locator('body').evaluate(async()=>{await window.__releaseOldRead();});
  await ready();saved=await downloaded();assert(X.utils.sheet_to_json(saved.Sheets.正常付款).every(row=>row['当前节点']==='最后上传的文件'),'较早上传的慢读取不能覆盖较晚上传');

  const negotiatedVersion=(date='',note='')=>{
   const book=X.read(data.negotiated,{cellNF:true,cellStyles:true}),sheet=book.Sheets[data.sheetName];sheet.L2={t:'s',v:date};sheet.O2={t:'s',v:note};
   X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([['核对说明'],['旧结果：付款节奏跟进-2026-11-13-V2.xlsx']]),'付款申请核对');
   return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
  };
  const version2='付款节奏跟进-2026-11-13-V2.xlsx',version3='付款节奏跟进-2026-11-13-V3.xlsx',missingDate=negotiatedVersion(),newDate=negotiatedVersion('2026-11-12','同名V3最新内容');
  const readNegotiated=async(bytes,name)=>{await upload('negotiated',bytes,name);await frame.locator('#negotiatedSheet').selectOption(data.sheetName);};
  await readNegotiated(missingDate,version2);await ready();assert.match(await frame.locator('#reviewPreview').innerText(),/V2\.xlsx/);assert.match(await frame.locator('#sourceVersion').innerText(),/V2\.xlsx/);
  await readNegotiated(missingDate,version3);
  for(const id of ['issueList','normalPreview','negotiatedPreview','reviewPreview','progressPreview','sourceVersion'])assert.equal(await frame.locator('#'+id).textContent(),'','换文件彻底清空旧结果 '+id);
  assert(await frame.locator('#download').isDisabled());await ready();
  const currentReview=await frame.locator('#reviewPreview').innerText();assert.match(currentReview,/V3\.xlsx/);assert.doesNotMatch(currentReview,/V2\.xlsx/);assert.match(await frame.locator('#sourceVersion').innerText(),/V3\.xlsx/);
  saved=await downloaded();let exportedReviews=JSON.stringify(X.utils.sheet_to_json(saved.Sheets.付款申请核对));assert.match(exportedReviews,/V3\.xlsx/);assert.doesNotMatch(exportedReviews,/V2\.xlsx/,'更新来源文件原来已有的核对sheet，不沿用旧说明');
  await readNegotiated(newDate,version3);await ready();saved=await downloaded();
  assert.equal(negotiatedRow(saved)['应付时间'],'2026-11-12');assert.equal(negotiatedRow(saved)['备注'],'同名V3最新内容');
  exportedReviews=JSON.stringify(X.utils.sheet_to_json(saved.Sheets.付款申请核对));assert.doesNotMatch(exportedReviews,/V2\.xlsx|应付时间为空或无法识别/);
  await frame.locator('#negotiatedFile').setInputFiles([]);assert.equal(await frame.locator('#negotiatedInfo').textContent(),'尚未引用');assert(await frame.locator('#download').isDisabled());assert(await frame.locator('#analyze').isDisabled());assert.equal(await frame.locator('#reviewPreview').textContent(),'');
  await readNegotiated(newDate,version3);await ready();
  const silentlyReplace=()=>frame.locator('#negotiatedFile').evaluate((input,{bytes,name})=>{const transfer=new DataTransfer();transfer.items.add(new File([new Uint8Array(bytes)],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));input.files=transfer.files;},{bytes:[...newDate],name:version3});
  await silentlyReplace();await frame.locator('#analyze').click();assert.match(await frame.locator('#status').textContent(),/来源版本不一致/);assert(await frame.locator('#download').isDisabled());assert.equal(await frame.locator('#reviewPreview').textContent(),'');
  await readNegotiated(newDate,version3);await ready();let unintendedDownloads=0;const countDownload=()=>unintendedDownloads++;page.on('download',countDownload);
  await silentlyReplace();await frame.locator('#download').click();assert.match(await frame.locator('#status').textContent(),/来源文件已更换/);assert(await frame.locator('#download').isDisabled());assert.equal(unintendedDownloads,0);page.off('download',countDownload);
  // A replacement event during an in-flight export must not restore the previous result.
  await readNegotiated(missingDate,version2);
  await frame.locator('body').evaluate(()=>{const original=FundsExport;window.__holdExport=true;window.FundsExport=async(...args)=>{const blob=await original(...args);if(window.__holdExport){window.__holdExport=false;return new Promise(resolve=>{window.__releaseExport=()=>resolve(blob);});}return blob;};});
  await frame.locator('#analyze').click();await confirmSummaryHeader();await frame.locator('body').evaluate(async()=>{while(!window.__releaseExport)await new Promise(resolve=>setTimeout(resolve,10));});
  await frame.locator('#negotiatedFile').evaluate((input,{bytes,name})=>{const transfer=new DataTransfer();transfer.items.add(new File([new Uint8Array(bytes)],name,{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));input.files=transfer.files;input.dispatchEvent(new Event('change',{bubbles:true}));},{bytes:[...newDate],name:version3});
  await frame.locator('#negotiatedInfo').filter({hasText:version3+'\n引用时间'}).waitFor();await frame.locator('body').evaluate(()=>window.__releaseExport());
  await frame.locator('#negotiatedSheet:not([disabled])').waitFor();assert(await frame.locator('#download').isDisabled());assert.equal(await frame.locator('#reviewPreview').textContent(),'');
  await frame.locator('#negotiatedSheet').selectOption(data.sheetName);await ready();saved=await downloaded();assert.equal(negotiatedRow(saved)['备注'],'同名V3最新内容');assert.doesNotMatch(JSON.stringify(X.utils.sheet_to_json(saved.Sheets.付款申请核对)),/V2\.xlsx/);

  await frame.locator('body').evaluate(()=>{
   const original=FundsCore.build;window.__buildDecisions=[];window.FundsCore={...FundsCore,build:(sources,decisions)=>{
    window.__buildDecisions.push(JSON.parse(JSON.stringify(decisions)));const result=original(sources,decisions);
    result.issues.push({id:'cache-decision-test',targetLabel:'测试人工核对',message:'请选择本次处理',resolved:Boolean(decisions['cache-decision-test']?.length),choices:[{value:'keep',label:'保留原值'}]});return result;
   }};
  });
  await frame.locator('#analyze').click();await confirmSummaryHeader();await frame.locator('[data-decision="cache-decision-test"]').selectOption('keep');
  await frame.locator('#download:not([disabled])').waitFor({timeout:60000});
  await upload('oa',oaVersion('换文件清空决定'));
  await frame.locator('#analyze:not([disabled])').click();await frame.locator('[data-decision="cache-decision-test"]').waitFor();
  assert.deepEqual(await frame.locator('body').evaluate(()=>window.__buildDecisions.at(-1)),{},'新文件不得继承旧核对决定');
  assert(await frame.locator('#download').isDisabled());
  await confirmSummaryHeader();await frame.locator('[data-decision="cache-decision-test"]').selectOption('keep');await frame.locator('#download:not([disabled])').waitFor();

  await frame.locator('body').evaluate(()=>{const original=File.prototype.arrayBuffer;window.__failNextRead=true;File.prototype.arrayBuffer=function(){if(window.__failNextRead){window.__failNextRead=false;return Promise.reject(Error('测试读取失败'));}return original.call(this);};});
  await upload('oa',oaVersion('失败文件'));
  await frame.locator('#oaInfo').filter({hasText:'读取失败'}).waitFor();assert(await frame.locator('#results').isHidden());assert(await frame.locator('#download').isDisabled());assert(await frame.locator('#analyze').isDisabled(),'读取失败不得回退到旧OA文件');
  await upload('oa',oaVersion('重新上传成功'));await frame.locator('#analyze:not([disabled])').waitFor();
  await page.evaluate(()=>localStorage.setItem('funds-export-versions',JSON.stringify({'2026-10-27':9})));
  await page.reload({waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();frame=page.frameLocator('iframe[data-tool="funds"]');await frame.locator('#ledgerFile:not([disabled])').waitFor();
  for(const kind of ['ledger','applications','oa','negotiated']){assert.equal(await frame.locator('#'+kind+'Info').textContent(),'尚未引用');assert.equal(await frame.locator('#'+kind+'File').evaluate(el=>el.files.length),0);}
  assert(await frame.locator('#analyze').isDisabled());assert(await frame.locator('#download').isDisabled());assert.equal(await frame.locator('#filenameHint').textContent(),'付款节奏跟进-2026-10-27-V10.xlsx');
  const supplierInfo=()=>frame.locator('#supplierDirectoryInfo');
  const supplierBook=(headers,row,bookType='xlsx')=>{
   const book=X.utils.book_new();
   X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,row]),'供应商名录');
   return Buffer.from(X.write(book,{type:'buffer',bookType}));
  };
  const reloadFunds=async()=>{
   await page.reload({waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
   frame=page.frameLocator('iframe[data-tool="funds"]');
   await frame.locator('#supplierDirectoryFile:not([disabled])').waitFor();
  };
  await frame.locator('#supplierDirectoryFile:not([disabled])').waitFor();
  assert.equal(await supplierInfo().textContent(),'尚未引用','供应商名录初始为可选');
  const firstName='供应商名录一.xlsx',nextName='供应商名录二.xls';
  await upload('supplierDirectory',supplierBook(['供应商名称','账期'],['正常供应商1',45]),firstName);
  await supplierInfo().filter({hasText:'已自动缓存'}).waitFor();
  await reloadFunds();
  await supplierInfo().filter({hasText:'已从浏览器缓存恢复'}).waitFor();
  assert.match(await supplierInfo().textContent(),/供应商名录一\.xlsx/);
  if(await frame.locator('#supplierDirectoryFile').evaluate(input=>input.files.length))await simulateSave('supplierDirectory',true);
  for(const kind of ['ledger','applications','oa','negotiated']){
   assert.equal(await frame.locator('#'+kind+'File').evaluate(input=>input.files.length),0);
   await upload(kind);
  }
  await frame.locator('#negotiatedSheet').selectOption(data.sheetName);await ready();
  saved=await downloaded();
  const restoredSupplier=X.utils.sheet_to_json(saved.Sheets.正常付款).find(row=>row['供应商全称']==='正常供应商1');
  assert.equal(restoredSupplier?.账期,'票到45天','刷新恢复的名录实际参与账期导出');

  await upload('supplierDirectory',supplierBook(['供应商全称','账期'],['正常供应商1',60],'biff8'),nextName);
  await supplierInfo().filter({hasText:'已自动缓存'}).waitFor();
  await simulateSave('supplierDirectory');
  await expectStale('supplierDirectory','analyze','供应商名录二.xls」内容已变化');
  await reloadFunds();
  await supplierInfo().filter({hasText:'已从浏览器缓存恢复'}).waitFor();
  assert.match(await supplierInfo().textContent(),/供应商名录二\.xls/,'有效替换写入最新缓存');
  await upload('supplierDirectory',supplierBook(['供应商名称','备注'],['正常供应商1','缺少账期']), '无效名录.xlsx');
  await supplierInfo().filter({hasText:'读取失败'}).waitFor();
  await reloadFunds();
  await supplierInfo().filter({hasText:'已从浏览器缓存恢复'}).waitFor();
  assert.match(await supplierInfo().textContent(),/供应商名录二\.xls/,'无效文件保留上次成功缓存');
  await frame.locator('#removeSupplierDirectory').click();
  await supplierInfo().filter({hasText:/^尚未引用$/}).waitFor();
  await reloadFunds();
  assert.equal(await supplierInfo().textContent(),'尚未引用','主动移除的名录刷新后不恢复');
  assert(await frame.locator('#removeSupplierDirectory').isDisabled());
  assert.deepEqual(errors,[]);
  console.log('PASS: latest sources and stale-result guards; supplier directory cache survives refresh, supplies exported terms, and handles replacement, invalid files and removal; refresh requires the four source files.');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exit(1);});
