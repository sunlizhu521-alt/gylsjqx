const assert=require('node:assert/strict'),fs=require('node:fs/promises');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js');
const base=process.env.QA_URL||'http://127.0.0.1:8899/',mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const pack=rows=>{const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),'Sheet1');return Buffer.from(X.write(b,{type:'buffer',bookType:'xlsx'}));};
const products=line=>pack([['物料编码','销售产品线'],['001',line||'健康办公'],['002','其他/配件'],['003','其他/成品']]);
const inputs={
 division:pack([['正确物料编码','SKU'],...['001','002','003','004'].map(code=>[code,'SKU'+code])]),
 warehouses:pack([['金蝶名称','仓库类型'],['仓库甲','材料仓']]),
 orders:pack([['单据编号','采购日期','供应商','单据状态','关闭状态','业务关闭','物料编码','物料名称','事业部','运营','采购数量','累计入库数量','剩余入库数量','交货日期','创建人','采购组织'],...['001','002','003','004'].map((code,i)=>['CG'+i,'2026-11-01','MATESIDE GLOBAL US INC.','已审核','未关闭','正常',code,'商品'+code,'事业部甲','运营甲',(i+1)*10,i+1,(i+1)*9,'2026-11-20','李奇','采购组织甲'])]),
 receipts:pack([['单据类型','单据编号','入库日期','供应商','单据状态','物料编码','物料名称','实收数量','仓库','订单单号','SKU'],...['001','002','003','004'].map((code,i)=>['标准采购入库','RK'+i,'2026-11-10','MATESIDE GLOBAL US INC.','已审核',code,'商品'+code,i+1,'仓库甲','CG'+i,'SKU'+code])])
};
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const context=await browser.newContext(),page=await context.newPage(),errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  await page.goto(base);await page.locator('button[data-tool="kingdee-purchase"]').click();
  let frame=await(await page.locator('iframe[data-tool="kingdee-purchase"]').elementHandle()).contentFrame();
  const ready=()=>frame.waitForFunction(()=>window.KingdeePurchaseCore&&!document.getElementById('divisionFile').disabled&&!document.getElementById('divisionReference').textContent.includes('正在恢复')&&!document.getElementById('warehousesReference').textContent.includes('正在恢复')&&!document.getElementById('productsReference').textContent.includes('正在恢复'));
  const upload=async(kind,buffer,name=kind+'.xlsx')=>{
   await frame.locator('#'+kind+'File').setInputFiles({name,mimeType,buffer});
   await frame.waitForFunction(kind=>!document.getElementById(kind+'File').value&&!document.getElementById('status').textContent.includes('正在读取'),kind);
  };
  const counts=async n=>{for(const kind of ['orders','receipts','deliveries'])assert.equal(await frame.locator('#'+kind+'Count').textContent(),'（'+n+' 条）');};
  const select=async category=>{await frame.locator('#productGroupFilter').evaluate(e=>e.open=true);await frame.locator('#productGroupNone').click();if(category)await frame.locator('#productGroupChoices input').evaluateAll((es,value)=>es.find(e=>e.value===value).click(),category);};
  await ready();
  for(const [name,value] of Object.entries({order:'已审核',creatorGroup:'采购履约',supplierGroup:'内部交易供应商',receipt:'已审核'}))assert.equal(await frame.locator('#'+name+'Summary').textContent(),value);
  for(const [kind,buffer] of Object.entries(inputs))await upload(kind,buffer);
  await counts(4);
  const mixedOrders=X.utils.sheet_to_json(X.read(inputs.orders).Sheets.Sheet1,{header:1});
  const mixedReceipts=X.utils.sheet_to_json(X.read(inputs.receipts).Sheets.Sheet1,{header:1});
  for(let i=0;i<3;i++){
   const o=[...mixedOrders[1]],r=[...mixedReceipts[1]];o[0]='PO-extra'+i;r[1]='RK-extra'+i;r[9]=o[0];
   if(i===0){o[3]='创建';r[4]='审核中';}else if(i===1)o[14]='外部人员';else{o[2]='外部供应商';r[3]=o[2];}
   mixedOrders.push(o);mixedReceipts.push(r);
  }
  await upload('orders',pack(mixedOrders));await upload('receipts',pack(mixedReceipts));await counts(4);
  for(const name of ['order','creatorGroup','supplierGroup','receipt']){await frame.locator('#'+name+'Filter').evaluate(e=>e.open=true);await frame.locator('#'+name+'All').click();}
  await counts(7);await upload('orders',inputs.orders);await upload('receipts',inputs.receipts);await counts(4);
  assert(await frame.locator('#productGroup').evaluate(e=>e.disabled));
  await upload('products',products());await counts(4);assert.equal(await frame.locator('#productGroup').evaluate(e=>e.disabled),false);
  await select('配件');await counts(2);
  await page.locator('h1').first().click();assert.equal(await frame.locator('#productGroupFilter').getAttribute('open'),null);
  await page.locator('button[data-tool="payment"]').click();await page.locator('button[data-tool="kingdee-purchase"]').click();await counts(2);
  const pending=page.waitForEvent('download');await frame.locator('#download').click();const download=await pending;
  const book=X.read(await fs.readFile(await download.path()),{type:'buffer',cellNF:true});
  assert.deepEqual(book.SheetNames,['采购订单汇总','采购入库汇总','交付情况']);
  for(const [kind,name,col] of [['orders','采购订单汇总',7],['receipts','采购入库汇总',8],['deliveries','交付情况',7]]){
   const sheet=book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1});assert.deepEqual(rows.slice(1).map(r=>r[col]),['001','002']);
   const preview=await frame.locator('#'+kind+'Preview thead th').allTextContents();assert.deepEqual(rows[0],preview);
   assert.equal(sheet['!autofilter'].ref,sheet['!ref']);
  }
  assert.equal(book.Sheets.采购订单汇总.K2.z,'0');assert.equal(book.Sheets.采购订单汇总.K2.w,'10');
  assert.equal(book.Sheets.采购入库汇总.N3.v,2);assert.equal(book.Sheets.交付情况.Q3.v,2);
  await select('成品');await counts(1);
  const finishedPending=page.waitForEvent('download');await frame.locator('#download').click();const finishedDownload=await finishedPending;
  const finishedBook=X.read(await fs.readFile(await finishedDownload.path()),{type:'buffer'});
  for(const [name,col] of [['采购订单汇总',7],['采购入库汇总',8],['交付情况',7]])assert.deepEqual(X.utils.sheet_to_json(finishedBook.Sheets[name],{header:1}).slice(1).map(r=>r[col]),['003']);
  await upload('products',products('售后配件'));await select('成品');await counts(1);await select('配件');await counts(2);
  await select('待核对');await counts(1);
  await select(null);await counts(0);await frame.locator('#productGroupAll').click();await counts(4);
  await upload('products',products('轮椅'),'新版商品维度.xlsx');await select('配件');await counts(1);
  await upload('products',pack([['错误列'],['无表头']]),'错误文件.xlsx');assert(await frame.locator('#download').isDisabled());assert(await frame.locator('#result').isHidden());
  await frame.locator('#clear-products').click();await counts(4);assert.equal(await frame.locator('#download').isDisabled(),false);
  await upload('products',products());await select('配件');
  await page.setViewportSize({width:390,height:844});
  const layout=await frame.locator('.uploads').evaluate(e=>({tops:[...e.children].map(n=>n.offsetTop),scroll:e.parentElement.scrollWidth,client:e.parentElement.clientWidth}));
  assert.equal(new Set(layout.tops).size,1);assert(layout.scroll>layout.client);
  await page.setViewportSize({width:1440,height:900});await page.reload();await page.locator('button[data-tool="kingdee-purchase"]').click();
  frame=await(await page.locator('iframe[data-tool="kingdee-purchase"]').elementHandle()).contentFrame();await ready();
  assert.match(await frame.locator('#divisionReference').textContent(),/已从浏览器恢复/);assert.match(await frame.locator('#warehousesReference').textContent(),/已从浏览器恢复/);
  assert.match(await frame.locator('#productsReference').textContent(),/products.xlsx[\s\S]*引用时间[\s\S]*已从浏览器恢复/);
  for(const kind of ['orders','receipts'])assert.equal(await frame.locator('#'+kind+'Reference').textContent(),'尚未上传');
  assert.equal(await frame.locator('#productGroup').evaluate(e=>e.disabled),false);assert(await frame.locator('#download').isDisabled());
  await upload('orders',inputs.orders);await upload('receipts',inputs.receipts);await select('配件');await counts(2);
  await frame.locator('#clear-products').click();await counts(4);
  await frame.waitForFunction(()=>localStorage.getItem('gylsjqx-kingdee-purchase-cache-invalid-products')===null);
  await page.reload();await page.locator('button[data-tool="kingdee-purchase"]').click();
  frame=await(await page.locator('iframe[data-tool="kingdee-purchase"]').elementHandle()).contentFrame();await ready();
  assert.equal(await frame.locator('#productsReference').textContent(),'尚未上传');assert(await frame.locator('#productGroup').evaluate(e=>e.disabled));assert.deepEqual(errors,[]);
  const orderRows=X.utils.sheet_to_json(X.read(inputs.orders).Sheets.Sheet1,{header:1});
  const early=[...orderRows[1]];early[1]='2026-10-15';early[13]='2026-11-15';orderRows.push(early,[...early]);
  const next=[...orderRows[1]];next[0]='CG-next';next[1]='2027-01-01';next[13]='2027-01-20';orderRows.push(next);
  const gap=[...orderRows[1]];gap[0]='CG-gap';gap[1]='2026-12-01';orderRows.push(gap);
  const receiptRows=X.utils.sheet_to_json(X.read(inputs.receipts).Sheets.Sheet1,{header:1});
  receiptRows[1][2]='2026-11-20';receiptRows[2][2]='2026-11-21';
  const nextReceipt=[...receiptRows[1]];nextReceipt[1]='RK-next';nextReceipt[2]='2027-01-10';nextReceipt[9]='CG-next';receiptRows.push(nextReceipt);
  const gapReceipt=[...receiptRows[1]];gapReceipt[1]='RK-gap';gapReceipt[2]='2026-12-10';gapReceipt[9]='CG-gap';receiptRows.push(gapReceipt);
  await upload('orders',pack(orderRows));await upload('receipts',pack(receiptRows));
  await frame.locator('#monthFilter').evaluate(e=>e.open=true);await frame.locator('#monthNone').click();assert(await frame.locator('#download').isDisabled());
  for(const month of ['2026-11','2027-01'])await frame.locator('#monthChoices input').evaluateAll((es,value)=>es.find(e=>e.value===value).click(),month);
  await counts(5);assert.equal(await frame.locator('#monthSummary').textContent(),'已选 2 个月');
  await page.locator('h1').first().click();assert.equal(await frame.locator('#monthFilter').getAttribute('open'),null);
  const dates=frame.locator('#deliveriesPreview tbody tr').first().locator('td.date-list');
  assert.deepEqual(await dates.allTextContents(),['2026-10-15\n2026-11-01','2026-11-15\n2026-11-20']);
  assert.equal(await dates.first().evaluate(e=>getComputedStyle(e).whiteSpace),'pre-line');
  const previewRows=frame.locator('#deliveriesPreview tbody tr');
  assert.equal(await previewRows.nth(0).locator('td').nth(18).textContent(),'按期');
  assert.equal(await previewRows.nth(1).locator('td').nth(17).textContent(),'1.00');
  assert.equal(await previewRows.nth(1).locator('td').nth(18).textContent(),'逾期');
  const multiplePending=page.waitForEvent('download');await frame.locator('#download').click();const multipleDownload=await multiplePending;
  assert.equal(multipleDownload.suggestedFilename(),'2026年11月-2027年01月（2个月）金蝶采购订单和采购入库单.xlsx');
  const multiBook=X.read(await fs.readFile(await multipleDownload.path()),{type:'buffer',cellNF:true});
  for(const name of multiBook.SheetNames)assert.equal(X.utils.sheet_to_json(multiBook.Sheets[name]).length,5);
  const delivery=multiBook.Sheets.交付情况;
  assert.equal(delivery.N1.v,'采购日期');assert.equal(delivery.N2.v,'2026-10-15\n2026-11-01');assert.equal(delivery.O2.z,'yyyy-mm-dd');assert.equal(delivery.P2.v,'2026-11-15\n2026-11-20');
  assert.equal(delivery.Q2.v,1);assert.equal(delivery.R2.v,0);assert.equal(delivery.S2.v,'按期');assert.equal(delivery.R3.v,1);assert.equal(delivery.S3.v,'逾期');assert.equal(delivery['!autofilter'].ref,'A1:T6');
  await frame.locator('#monthFilter').evaluate(e=>e.open=true);await frame.locator('#monthAll').click();assert.equal(await frame.locator('#receiptsCount').textContent(),'（6 条）');assert.deepEqual(errors,[]);
  console.log('PASS: 金蝶商品分类、采购日期与多交期、最晚交期判断、月份多选、默认筛选、预览下载及缓存。');
  await context.close();
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
