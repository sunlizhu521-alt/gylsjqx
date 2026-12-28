const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),Z=require('../vendor/jszip.min.js');
const root=path.resolve(__dirname,'..'),base=new URL(process.env.QA_URL||'https://fulfillment-check.test/'),mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
function makeXlsx(sheets){const b=X.utils.book_new();for(const [name,rows] of sheets)X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),name);return Buffer.from(X.write(b,{type:'buffer',bookType:'xlsx'}));}
function fixture(kind){
 const b=X.utils.book_new();
 if(kind==='purchase'){
  X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([
   ['供应商','单据编号','OA备货流程号','事业部','运营','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭','创建人','创建时间','采购日期'],
   ['合成甲公司','CGDD1','MDST-WCBH20260101001','旧部门','张三','001',10,10,0,'已关闭','业务关闭'],
   ['合成甲公司','CGDD2','MDST-WCBH20260101001','旧部门','张三','001',10,3,7,'未关闭','业务关闭','创建甲','2026-11-18 13:20:06','2026/11/8'],
   ['合成乙公司','CGDD3','','国内事业部','李四','001',10,5,5,'已关闭','正常','创建乙','2026-11-19 09:12:32','2026/11/9'],
   ['合成甲公司','CGDD4','MDST-WCBH20260101004','销售部-工厂','无','002',20,10,10,'未关闭','正常']
  ]),'采购');
 }else{
  for(const name of ['徐英','操思敏','邢芳芳','李奇']){
   let rows=[['事业部','销售分渠道','运营','OA备货流程号','供应商简称','采购订单号','物料编码','未交付数量']];
   if(name==='徐英'){
    rows.push(['旧部门','旧渠道','张三','MDST-WCBH20260101001','合成甲','CGDD1+CGDD2','001',7]);
    rows.push(['国内事业部','国内事业部','李四','MDST-WCBH20260101003','合成乙','CGDD3','001',5]);
   }else if(name==='邢芳芳'){
    rows=[['QA备货流程号','事业部','销售分渠道','供应商简称','物料编码','未交付数量'],['MDST-WCBH20260101004','销售部-工厂','销售部-工厂','合成甲','002',12]];
   }
   X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),name);
  }
  const other=X.utils.aoa_to_sheet([['其他原表'],[12]]);other.A2.c=[{a:'合成',t:'原批注保留'}];X.utils.book_append_sheet(b,other,'保留页');
 }
 return Buffer.from(X.write(b,{type:'buffer',bookType:'xlsx'}));
}
const purchase=fixture('purchase'),fulfillment=fixture('fulfillment');
const supplierFile=(suffix='一')=>makeXlsx([['供应商名录',[['供应商名称','供应商简称'],['合成甲公司','甲简称'+suffix],['合成乙公司','乙简称'+suffix]]]]);
const productFile=()=>makeXlsx([['商品维度',[['物料编码','销售产品线','销售系列','SKU','金蝶名称'],['001','护理线','电动系列','SKU-001','电动护理床'],['002','配件线','轮椅系列','SKU-002','轮椅配件']]]]);
const rosterFile=()=>makeXlsx([['花名册',[['姓名','一级部门'],['张三','海外事业一部'],['李四','国内事业部']]]]);
const channelsFile=()=>makeXlsx([['分渠道',[['运营','销售分渠道','事业部'],['张三','海外事业一部*欧盟组','海外事业一部']]]]);
async function upload(scope,kind,data=kind==='purchase'?purchase:fulfillment){await scope.locator('#'+kind+'File:not([disabled])').setInputFiles({name:kind+'.xlsx',mimeType:mime,buffer:data});}
async function ready(scope){await scope.locator('#download:not([disabled])').waitFor();}
async function download(page,scope,version){const wait=page.waitForEvent('download');await scope.locator('#download').click();const file=await wait,chunks=[];for await(const chunk of await file.createReadStream())chunks.push(chunk);assert.match(file.suggestedFilename(),new RegExp('^金蝶与订单履约比对-\\d{4}-\\d{2}-\\d{2}-V'+version+'\\.xlsx$'));return Buffer.concat(chunks);}

(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const context=await browser.newContext({acceptDownloads:true,viewport:{width:1440,height:950}}),page=await context.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
  await context.route('**/*',route=>{const url=new URL(route.request().url());if(url.origin!==base.origin)return route.abort();if(process.env.QA_URL)return route.continue();const relative=decodeURIComponent(url.pathname).slice(1)||'index.html';if(relative.split('/').includes('..'))return route.abort();const file=path.join(root,relative);if(!fs.existsSync(file))return route.fulfill({status:404,body:''});return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});});
  await page.goto(new URL('index.html',base).href,{waitUntil:'networkidle'});
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  const frame=page.frameLocator('iframe[data-tool="fulfillment-check"]');

  // 1. Upload 4 reference dimension tables and verify IndexedDB cache persistence across full reload
  await upload(frame,'directory',supplierFile());await frame.locator('#directoryReference').filter({hasText:'directory.xlsx'}).waitFor();
  await upload(frame,'product',productFile());await frame.locator('#productReference').filter({hasText:'product.xlsx'}).waitFor();
  await upload(frame,'roster',rosterFile());await frame.locator('#rosterReference').filter({hasText:'roster.xlsx'}).waitFor();
  await upload(frame,'channels',channelsFile());await frame.locator('#channelsReference').filter({hasText:'channels.xlsx'}).waitFor();

  await page.reload({waitUntil:'networkidle'});
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  for(const kind of ['directory','product','roster','channels']){
   await frame.locator('#'+kind+'Reference').filter({hasText:kind+'.xlsx'}).waitFor();
  }

  // 2. Upload purchase + fulfillment, reload page and verify ALL 6 files restore from browser cache automatically
  await upload(frame,'purchase');assert(await frame.locator('#download').isDisabled());
  await upload(frame,'fulfillment');await ready(frame);
  await page.reload({waitUntil:'networkidle'});
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  await ready(frame);
  await frame.locator('#purchaseReference').filter({hasText:'purchase.xlsx'}).waitFor();
  await frame.locator('#fulfillmentReference').filter({hasText:'fulfillment.xlsx'}).waitFor();
  assert.match(await frame.locator('#counts').innerText(),/采购 4 条.*按采购订单号 2.*按OA备货号 1/);

  await frame.locator('#view').selectOption('summary');
  const summaryHeaders=await frame.locator('#preview thead th').allInnerTexts();
  assert.equal(summaryHeaders[0],'是否调整');
  assert.equal(summaryHeaders[1],'核对结果');
  assert.deepEqual(summaryHeaders.slice(2,5),['跟单员','金蝶创建人','采购日期']);
  assert.equal(summaryHeaders[6],'销售分渠道');
  assert.equal(summaryHeaders[7],'运营');
  assert.equal(summaryHeaders[8],'OA备货流程号');
  assert.equal(summaryHeaders[9],'金蝶订单号');
  assert(await frame.locator('#filterOwnerWrap').isVisible(),'summary view should show 运营 filter');
  assert.equal(summaryHeaders.at(-2),'建议履约表动作');
  assert.equal(summaryHeaders.at(-1),'来源位置');
  for(const removed of ['金蝶四态分布','采购单号状态校准','OA号校准','履约采购订单号','金蝶采购数量','金蝶累计入库数量','金蝶目标剩余入库'])assert(!summaryHeaders.includes(removed));
  const statusOptions=await frame.locator('#filterStatusOptions input').evaluateAll(inputs=>inputs.map(el=>el.value));
  assert(statusOptions.includes('数量差异'));
  assert(!statusOptions.some(t=>/待核对|已关闭异常|仅采购|仅履约|剩余入库空/.test(t)));
  const summaryText=await frame.locator('#preview').innerText();
  assert.match(summaryText,/创建甲/);assert.match(summaryText,/2026-11-08/);assert.doesNotMatch(summaryText,/2026-11-18 13:20:06/);
  assert.match(summaryText,/订单履约表｜徐英｜第2行/);
  assert.match(summaryText,/采购订单表｜采购｜第3行/);
  assert.doesNotMatch(summaryText,/\.xlsx/);
  assert.match(summaryText,/海外事业一部\*欧盟组/);
  assert.match(summaryText,/MDST-WCBH20260101001/);
  assert.match(summaryText,/1\. 删除采购订单号：CGDD1\n2\. 保留采购订单号：CGDD2/);
  assert.match(summaryText,/1\. CGDD4-002-补充采购订单号/);
  assert.match(summaryText,/金蝶补充信息：金蝶缺OA号/);
  const actionStyle=await frame.locator('#preview td.action-col').first().evaluate(el=>({ws:getComputedStyle(el).whiteSpace,w:el.getBoundingClientRect().width}));
  assert.equal(actionStyle.ws,'pre','single action item must not wrap mid-line');
  assert(actionStyle.w>=340,'action column should be wide enough');
  const oaStyle=await frame.locator('#preview td.oa-col').first().evaluate(el=>({ws:getComputedStyle(el).whiteSpace,w:el.getBoundingClientRect().width}));
  const poStyle=await frame.locator('#preview td.po-col').first().evaluate(el=>({ws:getComputedStyle(el).whiteSpace,w:el.getBoundingClientRect().width}));
  assert.equal(oaStyle.ws,'pre','each MDST OA number must stay intact on its own line');assert(oaStyle.w>=185&&oaStyle.w<=230,'OA column width should fit one MDST code without breaking');
  assert.equal(poStyle.ws,'pre','each CGDD PO number must stay intact on its own line');assert(poStyle.w>=100&&poStyle.w<=130,'PO column width should fit one CGDD code without breaking');
  const ownerStyle=await frame.locator('#preview td.owner-col').first().evaluate(el=>({ws:getComputedStyle(el).whiteSpace,w:el.getBoundingClientRect().width}));
  assert.equal(ownerStyle.ws,'pre','each owner name should stay on its own line');assert(ownerStyle.w>=54&&ownerStyle.w<=90,'owner column width should stay compact around 3 CJK chars');

  // Verify keyword search sits before filterStatus, and collapsing hides the entire upload/rules section leaving only results
  const firstFilterInputId=await frame.locator('#filterPanel .field').first().locator('input,select').getAttribute('id');
  assert.equal(firstFilterInputId,'filterQuery','keyword search should appear before 核对结果 filter');
  await frame.locator('#toggleUpload').click();
  assert.equal(await frame.locator('#uploadPanel').evaluate(el=>el.open),false);
  assert.equal(await frame.locator('#uploadSection').isVisible(),false,'collapsing upload area should hide entire upload section');
  assert.equal(await frame.locator('#kingdeeStateRules').isVisible(),false,'collapsing upload area should also hide Kingdee state rules');
  const fullWidth=await frame.locator('#result').evaluate(el=>el.getBoundingClientRect().width);
  const bodyWidth=await frame.locator('body').evaluate(el=>el.clientWidth);
  assert(fullWidth>=bodyWidth-48,'result section should fill page width');
  await frame.locator('#toggleUpload').click();
  assert.equal(await frame.locator('#uploadSection').isVisible(),true);
  assert.equal(await frame.locator('#uploadPanel').evaluate(el=>el.open),true);

  // Verify Kingdee state rule card (including 业务终止) is visibly displayed below the download button
  assert(await frame.locator('#kingdeeStateRules').isVisible());
  assert.match(await frame.locator('#kingdeeStateRules').innerText(),/未关闭 \+ 业务关闭.*已关闭 \+ 正常.*已关闭 \+ 业务关闭.*业务终止/s);

  // Filter by non-zero non-blank Kingdee remaining qty across summary & orderDetail
  await frame.locator('#filterNonZeroPo').check();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条/);
  assert.doesNotMatch(await frame.locator('#preview').innerText(),/乙简称一/);
  await frame.locator('#view').selectOption('orderDetail');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 2 条金蝶订单/);
  assert.deepEqual(await frame.locator('#preview tbody tr td:nth-child(7)').allInnerTexts(),['CGDD4','CGDD2']);
  await frame.locator('#filterReset').click();
  await frame.locator('#view').selectOption('summary');

  // 同一字段取并集，跨字段取交集，切换视图保留共同筛选条件。
  const option=(id,value)=>frame.locator(`#${id}Options input[type="checkbox"][value="${value}"]`);
  const selectValues=async(id,...values)=>{
   await frame.locator('#'+id+'Summary').click();
   for(const value of values)await option(id,value).check();
   await page.keyboard.press('Escape');
   assert.equal(await frame.locator('#'+id).getAttribute('open'),null);
  };
  await selectValues('filterCreator','创建甲','创建乙');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条/);
  assert.equal(await option('filterMerchandiser','邢芳芳').count(),0);
  await frame.locator('#view').selectOption('detail');
  assert.equal(await frame.locator('#filterCreatorOptions input:checked').count(),2);
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条/);
  await frame.locator('#view').selectOption('orderDetail');
  assert.deepEqual(await frame.locator('#preview tbody tr td:nth-child(7)').allInnerTexts(),['CGDD2']);
  await frame.locator('#filterReset').click();
  await frame.locator('#view').selectOption('summary');
  await selectValues('filterCreator','__EMPTY__');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 1 \/ 3 条/);
  assert.match(await frame.locator('#preview').innerText(),/CGDD4/);
  await frame.locator('#filterReset').click();

  await frame.locator('#filterMerchandiserSummary').click();
  await option('filterMerchandiser','邢芳芳').check();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 1 \/ 3 条/);
  assert.match(await frame.locator('#preview').innerText(),/CGDD4/);
  assert.equal(await option('filterSupplier','乙简称一').count(),0);
  await option('filterMerchandiser','徐英').check();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  assert.equal(await option('filterSupplier','乙简称一').count(),1);
  await page.keyboard.press('Escape');
  await selectValues('filterSupplier','甲简称一');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条/);
  assert.doesNotMatch(await frame.locator('#preview').innerText(),/乙简称一/);
  await frame.locator('#view').selectOption('orderDetail');
  assert.equal(await frame.locator('#filterMerchandiserOptions input:checked').count(),2);
  assert(await option('filterSupplier','甲简称一').isChecked());
  await frame.locator('#filterMerchandiserSummary').click();
  await option('filterMerchandiser','徐英').uncheck();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 1 \/ 2 条金蝶订单/);
  assert.match(await frame.locator('#preview').innerText(),/邢芳芳/);
  await frame.locator('#filterMerchandiserAll').click();
  assert.equal(await frame.locator('#filterMerchandiserOptions input:checked').count(),0);
  assert(await option('filterSupplier','甲简称一').isChecked());
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 2 条金蝶订单/);
  await frame.locator('#filterQuery').click();
  await frame.locator('#filterReset').click();
  assert.equal(await frame.locator('#filterPanel details input:checked').count(),0);
  await frame.locator('#view').selectOption('summary');

  await frame.locator('#filterOnlyDiff').check();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  await frame.locator('#filterReset').click();

  await frame.locator('#view').selectOption('detail');
  assert(await frame.locator('#filterMatchModeWrap').isVisible());
  await selectValues('filterMatchMode','按OA备货号');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 1 \/ 3 条/);
  assert.match(await frame.locator('#preview').innerText(),/1\. 【CGDD4】整单方案：无需关闭，在原单CGDD4添加对应物料差异数量/);
  assert.match(await frame.locator('#preview').innerText(),/· 002（本行）：变更单第1行，剩余入库10 → 原采购订单变更（原采购订单数量由20调整到22）/);
  await frame.locator('#filterReset').click();

  await frame.locator('#view').selectOption('orderDetail');
  assert(await frame.locator('#filterOwnerWrap').isVisible());
  assert(await frame.locator('#filterStateWrap').isVisible());
  await selectValues('filterState','未关闭+业务关闭');
  assert.deepEqual(await frame.locator('#preview tbody tr td:nth-child(7)').allInnerTexts(),['CGDD2']);
  await selectValues('filterState','未关闭+正常');
  assert.deepEqual(await frame.locator('#preview tbody tr td:nth-child(7)').allInnerTexts(),['CGDD4','CGDD2']);
  await frame.locator('#filterReset').click();
  await frame.locator('#filterQuery').fill('MDST-WCBH20260101004');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 1 \/ 2 条金蝶订单/);
  assert.match(await frame.locator('#preview').innerText(),/CGDD4/);
  await frame.locator('#filterReset').click();
  // Verify searching by full supplier name still matches rows displayed with supplier short name from directory
  await frame.locator('#view').selectOption('summary');
  await frame.locator('#filterQuery').fill('合成甲公司');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条/);
  assert.match(await frame.locator('#preview').innerText(),/甲简称一/);
  await frame.locator('#filterReset').click();

  // Verify "是否调整" checkbox hides adjusted row, survives reload, can be revealed, and resets on re-upload of purchase/fulfillment
  await frame.locator('#view').selectOption('summary');
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  await frame.locator('#preview tbody tr input.adjusted-check').first().click();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条｜已调整隐藏 1 条/);
  assert.equal(await frame.locator('#filterShowAdjustedLabel').innerText(),'显示已调整（1）');
  await page.reload({waitUntil:'networkidle'});
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  await ready(frame);
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条｜已调整隐藏 1 条/);
  await frame.locator('#filterShowAdjusted').check();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  assert.equal(await frame.locator('#preview tbody tr.row-adjusted input.adjusted-check:checked').count(),1);
  await frame.locator('#filterShowAdjusted').uncheck();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条｜已调整隐藏 1 条/);
  // Re-uploading purchase clears adjusted flags and re-validates all rows
  await upload(frame,'purchase');await ready(frame);
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  assert.equal(await frame.locator('#filterShowAdjustedLabel').innerText(),'显示已调整（0）');
  // Re-uploading fulfillment also clears adjusted flags
  await frame.locator('#preview tbody tr input.adjusted-check').first().click();
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 2 \/ 3 条｜已调整隐藏 1 条/);
  await upload(frame,'fulfillment');await ready(frame);
  assert.match(await frame.locator('#filterSummary').innerText(),/当前显示 3 \/ 3 条/);
  assert.equal(await frame.locator('#filterShowAdjustedLabel').innerText(),'显示已调整（0）');

  // 3. Download 9-sheet workbook and verify exact preservation + integer 0 format
  const first=await download(page,frame,1),book=X.read(first,{type:'buffer',cellNF:true});
  assert.deepEqual(book.SheetNames,['汇总','差异明细','金蝶订单明细','采购','徐英','操思敏','邢芳芳','李奇','保留页']);
  assert.equal(book.Sheets.汇总.G1.v,'运营');
  assert.equal(book.Sheets.汇总.H1.v,'OA备货流程号');
  assert.equal(book.Sheets.汇总.I1.v,'金蝶订单号');
  assert.equal(book.Sheets.差异明细.A2.v,'数量差异');
  assert.equal(book.Sheets.差异明细.C2.v,'徐英');
  assert.equal(book.Sheets.差异明细.D2.v,'创建乙');
  assert.equal(book.Sheets.差异明细.E2.v,'2026-11-09');
  assert.equal(book.Sheets.差异明细.K2?.v??'','CGDD3');
  assert.equal(book.Sheets.差异明细.L2.v,'乙简称一');
  for(const name of ['汇总','差异明细','金蝶订单明细'])for(const cell of Object.values(book.Sheets[name]))if(cell?.t==='n'){assert.equal(cell.z,'0',name+' number format should be 0');}
  const a=await Z.loadAsync(fulfillment),b=await Z.loadAsync(first);
  for(const n of Object.keys(a.files).filter(n=>/^xl\/(worksheets|comments|drawings)\//.test(n)&&!a.files[n].dir))assert.equal(await a.file(n).async('base64'),await b.file(n).async('base64'),n);

  // 4. Shared cache check with 「订单履约表整理」
  await page.locator('[data-tool="fulfillment"]').first().click();
  const fFrame=page.frameLocator('iframe[data-tool="fulfillment"]');
  await fFrame.locator('#product-reference').filter({hasText:'product.xlsx'}).waitFor();
  await fFrame.locator('#roster-reference').filter({hasText:'roster.xlsx'}).waitFor();
  await fFrame.locator('#channels-reference').filter({hasText:'channels.xlsx'}).waitFor();

  // 5. Switch back, verify replacement, invalid upload blocking, clear cache, mobile layout
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  await upload(frame,'directory',supplierFile('二'));await ready(frame);
  await frame.locator('#view').selectOption('detail');
  assert.match(await frame.locator('#preview').innerText(),/乙简称二/);
  await upload(frame,'directory',Buffer.from('broken'));
  await frame.locator('#status').filter({hasText:'读取失败'}).waitFor();
  assert(await frame.locator('#download').isDisabled());
  await frame.locator('#directoryClear').click();await ready(frame);
  assert.match(await frame.locator('#preview').innerText(),/合成乙公司/);

  await page.setViewportSize({width:390,height:844});
  const dims=await frame.locator('body').evaluate(b=>[b.clientWidth,b.scrollWidth]);
  assert(dims[1]<=dims[0]+2,'page should not overflow on mobile');
  await page.setViewportSize({width:1440,height:950});

  for(const kind of ['purchase','fulfillment','product','roster','channels'])await frame.locator('#'+kind+'Clear').click();
  await page.reload({waitUntil:'networkidle'});
  await page.locator('[data-tool="fulfillment-check"]').first().click();
  await frame.locator('#purchaseReference').filter({hasText:'尚未引用文件'}).waitFor();
  await frame.locator('#fulfillmentReference').filter({hasText:'尚未引用文件'}).waitFor();
  await frame.locator('#productReference').filter({hasText:'尚未引用文件'}).waitFor();

  // 6. The preview and the actual second download must agree on all five adjustment safeguards.
  const ph=['供应商','单据编号','OA备货流程号','事业部','运营','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭'];
  const fh=['事业部','销售分渠道','运营','OA备货流程号','供应商简称','采购订单号','物料编码','未交付数量'];
  const po=(n,oa,q,closed='未关闭')=>['合成甲公司','CGDD'+n,'MDST-OA'+oa,'国内事业部','张三','M'+n,(q||10),closed==='已关闭'?10:0,q,closed,'正常'];
  const fu=(n,oa,q,id='CGDD'+n)=>['国内事业部','国内事业部','张三','MDST-OA'+oa,n===5?'异名乙公司':'合成甲',id,'M'+n,q];
  const orders=[po(1,1,10),po(2,2,3),po(2,3,7),po(3,4,3),po(3,5,7),po(4,6,null),po(4,6,0,'已关闭'),po(5,7,5)];
  const demand=[fu(1,1,null),fu(2,2,7),fu(2,3,3),fu(3,5,5,''),fu(3,4,4,''),fu(4,6,5),fu(5,7,5)];
  await upload(frame,'purchase',makeXlsx([['采购',[ph,...orders]]]));
  await upload(frame,'fulfillment',makeXlsx(['徐英','操思敏','邢芳芳','李奇'].map((name,i)=>[name,i?[fh]:[fh,...demand]])));
  await ready(frame);
  await frame.locator('#view').selectOption('summary');
  const statuses=()=>frame.locator('#preview tbody tr td:nth-child(2)').allInnerTexts();
  const before=await statuses(),menu=frame.locator('#filterStatus');
  await menu.locator('summary').click();
  await menu.locator('input[value="信息异常"]').check();
  assert.deepEqual(await statuses(),['信息异常']);
  await menu.locator('input[value="数量差异"]').check();
  assert.deepEqual(await statuses(),before.filter(s=>['信息异常','数量差异'].includes(s)));
  assert.equal(await menu.locator('input:checked').count(),2);
  await frame.locator('#filterQuery').click();
  assert.equal(await menu.getAttribute('open'),null);
  await frame.locator('#filterQuery').fill('M1');
  assert.deepEqual(await statuses(),['信息异常']);
  await frame.locator('#view').selectOption('detail');
  assert.equal(await menu.locator('input:checked').count(),2);
  await menu.locator('summary').click();
  await menu.locator('#filterStatusAll').click();
  assert.equal(await menu.locator('input:checked').count(),0);
  assert.equal(await frame.locator('#filterQuery').inputValue(),'M1');
  await menu.locator('input[value="信息异常"]').check();
  await page.keyboard.press('Escape');
  assert.equal(await menu.getAttribute('open'),null);
  await frame.locator('#filterReset').click();
  await frame.locator('#view').selectOption('summary');
  assert.deepEqual(await statuses(),before);
  await frame.locator('#filterOnlyDiff').check();
  const preview=await frame.locator('#preview').innerText();
  assert.match(preview,/供应商名称差异/);
  assert.match(preview,/原采购订单数量由3调整到4/);
  assert.match(preview,/原采购数量7改为5/);
  assert.doesNotMatch(preview,/原采购数量10改为9|合并调整/);
  assert.match(preview,/CGDD5】建议整单关闭/);
  assert.match(preview,/向异名乙公司新建采购订单.*5件/);
  const second=X.read(await download(page,frame,2),{type:'buffer',cellNF:true});
  const rows=name=>X.utils.sheet_to_json(second.Sheets[name],{header:1,defval:null}).slice(1);
  const byCode=code=>rows('汇总').filter(r=>r[12]===code);
  assert.equal(byCode('M1')[0][0],'信息异常');
  assert.deepEqual(byCode('M2').map(r=>r[17]),[4,-4]);
  assert.match(byCode('M3').find(r=>r[7]==='MDST-OA4').at(-3),/原采购订单数量由3调整到4/);
  assert.match(byCode('M3').find(r=>r[7]==='MDST-OA5').at(-3),/原采购数量7改为5/);
  assert.equal(byCode('M4')[0].at(-3)??'','');
  assert.match(byCode('M5')[0].at(-3),/供应商名称差异/);
  for(const name of ['汇总','差异明细','金蝶订单明细']){
   const text=rows(name).flat().join(' ');
   assert.match(text,name==='汇总'?/建议整单关闭/:/行终止（剩余5→0）/);
   assert.match(text,/向异名乙公司新建采购订单.*5件/);
   assert.match(text,/供应商名称差异/);
  }
  assert.deepEqual(errors,[]);
  console.log('PASS: OA differences, per-material totals, invalid quantities, mixed closed rows and supplier warnings in preview and V2 download');
  console.log('PASS: 6-file IndexedDB cache + reload restore, PO/OA calibration, golden-dimension summary, interactive filters, shared cache, 9-sheet preservation, integer 0 format, mobile layout');
  await browser.close();
 }catch(e){await browser.close();throw e;}
})().catch(e=>{console.error(e);process.exitCode=1;});
