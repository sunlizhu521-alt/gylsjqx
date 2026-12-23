const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const assert=require('node:assert/strict'),fs=require('node:fs/promises');
const X=require('../../vendor/xlsx.full.min.js');
const MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const categories={regular:['常规备货','file-4'],b2b:['2B订单','demand-b2b'],electronic:['电控部门订单','demand-electronic'],parts:['配件需求','demand-parts']};
const code=i=>String(i+1).padStart(4,'0');
function file(name,rows,sheet='数据'){
 const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet(rows),sheet);
 return {name,mimeType:MIME,buffer:Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}))};
}
const division=(prefix='采购')=>file('共用采购分工.xlsx',[
 ['备货OA物料编码','正确物料编码','采购下单人','供应商简称','供应商名称','起订量','生产周期'],
 ...Array.from({length:25},(_,i)=>[code(i),'C'+code(i),prefix+(i%2?'乙':'甲'),'合成供应商','合成供应商',5,'30天']),
],'产品线明细');
const shared={
 'file-1':file('共用商品分类.xlsx',[['物料编码','','SKU','物料名称','销售产品线','销售系列'],...Array.from({length:25},(_,i)=>['C'+code(i),'','SKU'+i,'合成物料'+i,'产品线甲','系列甲'])]),
 'file-2':division(),
 'file-3':file('共用花名册.xlsx',[['姓名','一级部门'],['张三','事业部甲'],['李四','事业部甲'],['王五','事业部乙']]),
 'file-5':file('共用新加坡.xlsx',[['供应商名称','系列'],['合成供应商','系列甲']]),
};
const demand=(name,quantity,count=2,applicants=['张三','李四'])=>file(name,[
 ['备货OA物料编码','数量','申请人','流程号','采购主体'],
 ...Array.from({length:count},(_,i)=>[code(i),quantity+i,applicants[i%applicants.length],name+'-'+i,i===0?'来源采购主体':'']),
]);
const sum=(quantity,count)=>count*quantity+count*(count-1)/2;

(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8948/',out=process.env.QA_ARTIFACT_DIR||'/private/tmp/beihuo-category-pages';
 await fs.mkdir(out,{recursive:true});
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const context=await browser.newContext({viewport:{width:1500,height:1100},acceptDownloads:true});
  const page=await context.newPage(),errors=[];
  page.on('pageerror',e=>errors.push(e.message));
  await page.clock.setFixedTime(new Date('2026-11-30T02:00:00Z'));
  await context.route('**/*',route=>new URL(route.request().url()).origin===new URL(base).origin?route.continue():route.abort());
  await page.goto(base+'beihuo/index.html',{waitUntil:'networkidle'});
  const ready=()=>page.waitForFunction(()=>document.querySelectorAll('[data-upload]').length===5&&document.querySelector('#categoryTabs [aria-selected="true"]'));
  await ready();
  // Seed the existing v1 keys, rather than constructing a new-category cache.
  const legacy={...shared,'file-4':demand('旧缓存常规.xlsx',10,25)};delete legacy['file-5'];
  await page.evaluate(async entries=>{
   const db=await new Promise((resolve,reject)=>{const r=indexedDB.open('gylsjqx-beihuo-latest-files',1);r.onsuccess=()=>resolve(r.result);r.onerror=()=>reject(r.error);});
   await new Promise((resolve,reject)=>{
    const tx=db.transaction('files','readwrite'),store=tx.objectStore('files');
    for(const [id,{name,bytes}]of entries){const file=new File([new Uint8Array(bytes)],name);store.put({id,file,name,size:file.size,applied:true,savedAt:'2026-11-29T03:00:00Z',appliedAt:'2026-11-29T03:00:00Z',typeLabel:'Excel'});}
    tx.oncomplete=resolve;tx.onerror=tx.onabort=()=>reject(tx.error);
   });db.close();
  },Object.entries(legacy).map(([id,f])=>[id,{name:f.name,bytes:[...f.buffer]}]));
  await page.reload();await ready();
  const expectRows=async(quantity,count)=>{
   await page.waitForFunction(({quantity,count})=>state.demandRows.length===count&&state.demandRows[0]?.quantityNumber===quantity,{quantity,count});
   assert.equal(Number((await page.locator('#beihuoTotal').innerText()).replace(/,/g,'')),sum(quantity,count));
  };
  const choose=async category=>{
   await page.locator(`[data-category="${category}"]`).click();
   await page.waitForFunction(category=>state.activeCategory===category,category);
   assert.equal(await page.locator('#categoryTabs [aria-selected="true"]').innerText(),categories[category][0]);
   assert.equal(await page.locator(`#demandSlot [data-upload="${categories[category][1]}"]`).count(),1);
  };
  const upload=async(id,source)=>{
   await page.locator(`[data-upload="${id}"]`).setInputFiles(source);
   await page.waitForFunction(({id,name})=>state.records.get(id)?.name===name,{id,name:source.name});
  };
  const snapshot=()=>page.evaluate(()=>({
   entity:state.purchaseEntityOverride,page:state.currentPage,filters:[...state.filters].map(([k,v])=>[k,[...v]]),
   rows:state.demandRows.map(({materialCode,quantityNumber,supplierDeliveryDate,supplierRemarks})=>({materialCode,quantityNumber,supplierDeliveryDate,supplierRemarks})),
  }));
  assert.equal(await page.evaluate(()=>state.activeCategory),'regular');await expectRows(10,25);
  assert.equal(await page.locator('#slotGrid [data-upload]').count(),4);
  await page.locator('#purchaseEntityInput').fill('常规手填主体');
  await page.locator('#nextPageButton').click();assert.equal(await page.evaluate(()=>state.currentPage),2);
  await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().fill('2026-12-08');await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().press('Tab');
  await page.locator('[data-supplier-field="supplierRemarks"]').first().fill('常规手填反馈');await page.locator('[data-supplier-field="supplierRemarks"]').first().press('Tab');
  await page.locator('[data-filter-button="salesSeries"]').click();await page.locator('[data-filter-key="salesSeries"][value="系列甲"]').check();
  await page.locator('#nextPageButton').click();
  const regularSnapshot=await snapshot();
  for(const [category,quantity,count,applicants]of [['b2b',100,2,['张三','李四']],['electronic',200,3,['王五']],['parts',300,1,['']]]){
   await choose(category);assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(),true);
   assert.equal(await page.evaluate(()=>state.demandRows.length),0);
   await upload(categories[category][1],demand(category+'.xlsx',quantity,count,applicants));await expectRows(quantity,count);
   if(category==='b2b'||category==='electronic'){
    await page.locator('[data-b2b-bulk="purchaseEntity"]').fill(category+'手填主体');await page.locator('#applyB2bBulkButton').click();
    await page.locator('[data-b2b-field="supplierDeliveryDate"]').first().fill('2026-12-03');await page.locator('[data-b2b-field="supplierDeliveryDate"]').first().press('Tab');
    await page.locator('[data-b2b-field="supplierRemarks"]').first().fill(category+'备注');await page.locator('[data-b2b-field="supplierRemarks"]').first().press('Tab');
   }else{
    await page.locator('#purchaseEntityInput').fill(category+'手填主体');
    await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().fill('2026-12-03');await page.locator('[data-supplier-field="supplierDeliveryDate"]').first().press('Tab');
    await page.locator('[data-supplier-field="supplierRemarks"]').first().fill(category+'备注');await page.locator('[data-supplier-field="supplierRemarks"]').first().press('Tab');
   }
  }
  await choose('regular');await expectRows(10,25);assert.deepEqual(await snapshot(),regularSnapshot,'category switches preserve edits, filters and page');
  await choose('b2b');await expectRows(100,2);assert.equal(await page.locator('[data-b2b-bulk="purchaseEntity"]').inputValue(),'b2b手填主体');
  assert.equal(await page.locator('[data-b2b-field="supplierDeliveryDate"]').first().inputValue(),'2026-12-03');
  assert.equal(await page.locator('[data-b2b-field="supplierRemarks"]').first().inputValue(),'b2b备注');
  const beforeSingapore=await snapshot();await upload('file-5',shared['file-5']);
  await page.waitForFunction(()=>!state.loading&&!state.dirty&&!libraryPending);assert.deepEqual(await snapshot(),beforeSingapore);
  const singaporeEntity='VOCIC INTERNATIONAL TECHNOLOGY PTE. LTD.';
  for(const category of ['b2b','electronic','parts','regular']){
    await choose(category);
    await page.waitForFunction(()=>!state.loading&&!state.dirty&&state.demandRows.length&&state.demandRows.every(r=>r.singaporeOrder==='是'));
    assert.equal(await page.locator('#detailTableHead th').nth(1).innerText(),'是否新加坡公司下单');
    assert((await page.locator('#detailTableBody tr td:nth-child(2)').allTextContents()).every(value=>value==='是'));
    assert(await page.evaluate(company=>state.filteredRows.every(row=>row.purchaseEntity===company),singaporeEntity));
    assert.equal(await page.locator('[data-b2b-field="purchaseEntity"]').count(),0);
  }
  await upload('file-2',division('新采购'));await page.waitForFunction(()=>state.demandRows.every(r=>r.buyer.startsWith('新采购')));
  for(const category of ['b2b','electronic','parts']){await choose(category);await page.waitForFunction(()=>state.demandRows.length&&state.demandRows.every(r=>r.buyer.startsWith('新采购')));}

  async function download(button='#downloadBuyerWorkbookButton'){
   await page.locator(button+':not([disabled])').waitFor();const event=page.waitForEvent('download');await page.locator(button).click();
   const result=await event,bytes=await fs.readFile(await result.path());return {name:result.suggestedFilename(),bytes};
  }
  await choose('b2b');await expectRows(100,2);
  const combined=await download();assert.equal(combined.name,'2026-11-30-合并-2B订单+张三&李四.xlsx');
  const workbook=X.read(combined.bytes,{cellNF:true,cellStyles:true});assert.deepEqual(workbook.SheetNames,['汇总']);
  for(const sheet of Object.values(workbook.Sheets))assert.equal(sheet['!autofilter']?.ref,sheet['!ref']);
  assert.deepEqual(X.utils.sheet_to_json(workbook.Sheets.汇总,{header:1}).slice(1).map(r=>r[9]),[100,101]);
  assert.deepEqual([workbook.Sheets.汇总.B2.v,workbook.Sheets.汇总.B3.v],['是','是']);
  assert.deepEqual([workbook.Sheets.汇总.E2.v,workbook.Sheets.汇总.E3.v],[singaporeEntity,singaporeEntity]);
  const zipped=await download('#downloadDetailButton');assert.equal(zipped.name,'2026-11-30-b2b-2B订单+张三&李四.zip');
  const zipNames=await page.evaluate(async bytes=>Object.keys((await JSZip.loadAsync(new Uint8Array(bytes))).files),[...zipped.bytes]);
  assert.deepEqual(zipNames,['2026-11-30-b2b-2B订单+张三-1-新采购甲.xlsx','2026-11-30-b2b-2B订单+李四-2-新采购乙.xlsx']);
  await page.locator('[data-filter-button="buyer"]').click();await page.locator('[data-filter-key="buyer"][value="新采购乙"]').check();
  const filtered=await download();assert.equal(filtered.name,'2026-11-30-合并-2B订单+李四.xlsx');
  assert.equal(X.utils.sheet_to_json(X.read(filtered.bytes).Sheets.汇总).length,1);await page.locator('#clearFiltersButton').click();
  await choose('parts');assert.equal((await download()).name,'2026-11-30-合并-配件需求+未填写申请人.xlsx');
  await page.reload();await ready();await expectRows(10,25);
  for(const [category,quantity,count]of [['b2b',100,2],['electronic',200,3],['parts',300,1]]){await choose(category);await expectRows(quantity,count);}

  // A delayed parser must not write its rows into the page selected meanwhile.
  await choose('b2b');await page.evaluate(()=>{
   const original=readTableRows;window.qaOriginalRead=original;
   readTableRows=async function(record,...args){if(record?.name==='slow-b2b.xlsx'&&!window.qaHeld){window.qaHeld=true;await new Promise(resolve=>{window.qaReleaseRead=resolve;});}return original(record,...args);};
  });
  await page.locator('[data-upload="demand-b2b"]').setInputFiles(demand('slow-b2b.xlsx',400));
  await page.waitForFunction(()=>window.qaHeld);await choose('regular');await expectRows(10,25);
  await page.evaluate(()=>window.qaReleaseRead());await page.waitForTimeout(100);await expectRows(10,25);
  await choose('b2b');await expectRows(400,2);
  await page.evaluate(()=>{window.qaHeld=false;});
  await page.locator('[data-upload="demand-b2b"]').setInputFiles(demand('slow-b2b.xlsx',500));
  await page.waitForFunction(()=>window.qaHeld);
  await page.locator('[data-upload="demand-b2b"]').setInputFiles(demand('latest-b2b.xlsx',600));
  await page.evaluate(()=>window.qaReleaseRead());await expectRows(600,2);
  await page.waitForFunction(()=>state.records.get('demand-b2b')?.name==='latest-b2b.xlsx');
  await page.evaluate(()=>{readTableRows=window.qaOriginalRead;});

  await page.evaluate(()=>{
   const put=IDBObjectStore.prototype.put;IDBObjectStore.prototype.put=function(...args){IDBObjectStore.prototype.put=put;const result=put.apply(this,args);this.transaction.abort();return result;};
  });
  await page.locator('[data-upload="demand-b2b"]').setInputFiles(demand('failed-save.xlsx',700));
  await page.waitForFunction(()=>document.querySelector('#libraryState').textContent.includes('保存失败'));await expectRows(600,2);
  assert.equal(await page.evaluate(()=>state.records.get('demand-b2b').name),'latest-b2b.xlsx');
  await choose('parts');await page.locator('[data-upload="demand-parts"]').setInputFiles({name:'损坏需求.xlsx',mimeType:MIME,buffer:Buffer.from([0x50,0x4b,0x03,0x04])});
  await page.waitForFunction(()=>state.records.get('demand-parts')?.name==='损坏需求.xlsx'&&state.demandRows.length===0);
  assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(),true);
  await choose('b2b');await expectRows(600,2);

  // Freeze a ZIP write, switch tabs, then release: the download stays on its original category.
  await page.evaluate(()=>{
   const generate=JSZip.prototype.generateAsync;window.qaOriginalGenerate=generate;
   JSZip.prototype.generateAsync=async function(...args){if(!window.qaExportHeld){window.qaExportHeld=true;await new Promise(resolve=>{window.qaReleaseExport=resolve;});}return generate.apply(this,args);};
  });
  const downloading=page.waitForEvent('download');await page.locator('#downloadBuyerWorkbookButton').click();await page.waitForFunction(()=>window.qaExportHeld);
  await choose('regular');await expectRows(10,25);assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(),true);
  await page.evaluate(()=>window.qaReleaseExport());const frozen=await downloading;
  assert.equal(frozen.suggestedFilename(),'2026-11-30-合并-2B订单+张三&李四.xlsx');
  const frozenBook=X.read(await fs.readFile(await frozen.path()));assert.deepEqual(X.utils.sheet_to_json(frozenBook.Sheets.汇总,{header:1}).slice(1).map(r=>r[9]),[600,601]);
  await page.evaluate(()=>{JSZip.prototype.generateAsync=window.qaOriginalGenerate;});
  await choose('parts');await page.locator('[data-delete="demand-parts"]').click();
  await page.waitForFunction(()=>!state.records.get('demand-parts'));assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(),true);
  await choose('electronic');await expectRows(200,3);
  await page.locator('.detail-panel').screenshot({path:out+'/four-category-pages-desktop.png'});
  await page.setViewportSize({width:600,height:950});
  assert.equal(await page.locator('#categoryTabs').evaluate(el=>{const tops=[...el.querySelectorAll('button')].map(b=>Math.round(b.getBoundingClientRect().top));return new Set(tops).size;}),1);
  assert.equal(await page.locator('#slotGrid').evaluate(el=>{const tops=[...el.children].map(c=>Math.round(c.getBoundingClientRect().top));return new Set(tops).size;}),1);
  await page.locator('.detail-panel').screenshot({path:out+'/four-category-pages.png'});
  const home=await page.context().newPage();home.on('pageerror',error=>errors.push(error.message));
  await home.goto(base,{waitUntil:'networkidle'});await home.locator('.tool-tab[data-tool="beihuo"]').click();
  const embedded=home.frameLocator('iframe[data-tool="beihuo"]');await embedded.locator('#demandSlot [data-upload]').waitFor();
  await embedded.locator('[data-category="b2b"]').click();await embedded.locator('#categoryTabs [data-category="b2b"][aria-selected="true"]').waitFor();
  await embedded.locator('#detailTableBody tr').first().waitFor();await embedded.locator('[data-b2b-bulk="purchaseEntity"]').fill('首页保留主体');await embedded.locator('#applyB2bBulkButton').click();
  await home.locator('.tool-tab[data-tool="funds"]').click();await home.locator('.tool-tab[data-tool="beihuo"]').click();
  assert.equal(await embedded.locator('#categoryTabs [aria-selected="true"]').innerText(),'2B订单');
  assert.equal(await embedded.locator('[data-b2b-bulk="purchaseEntity"]').inputValue(),'首页保留主体');
  assert.equal(await embedded.locator('#detailTableBody tr').count(),2);await home.close();
  page.once('dialog',async dialog=>{assert.match(dialog.message(),/四|所有|全部/);await dialog.accept();});await page.locator('#clearCacheButton').click();
  await page.waitForFunction(()=>state.records.size===0);
  for(const category of Object.keys(categories)){await choose(category);assert.equal(await page.locator('#downloadBuyerWorkbookButton').isDisabled(),true);assert.equal(await page.evaluate(()=>state.demandRows.length),0);}
  await page.reload();await ready();assert.equal(await page.locator('#uploadedCount').innerText(),'0');
  assert.deepEqual(errors,[]);console.log(JSON.stringify({status:'PASS',base,legacyCache:true,categories:4,sharedDimensions:true,independentFilesEditsFiltersPagination:true,latestUploadWins:true,failedSavePreserves:true,parseFailureIsolated:true,downloadSnapshot:true,applicantNames:true,reloadAndClear:true,mobileSingleRow:true,homepageRetainsCategory:true,errors}));
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
