const fs=require('node:fs/promises'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../internal-statement-core.js');
const JSZip=require('../vendor/jszip.min.js'),{PDFDocument}=require('../vendor/pdf-lib.min.js'),{createHash}=require('node:crypto');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const expectedDate=month=>new Date(Date.UTC(Number(month.slice(0,4)),Number(month.slice(5)),10)).toISOString().slice(0,10);
const headers=['供应商','采购组织','单据编号','业务日期','物料编码','物料名称','计价数量','含税单价','价税合计','金额','备注','源单编号','实收数量'];
const workbook=(rows,columns=headers)=>{const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([columns,...rows]),'Sheet1');return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));};
function synthetic(kind){
 const rows=[];
 if(kind==='receipt'){
  for(let i=0;i<70;i++)rows.push(['合成供应商甲','合成采购组织甲',i===0?'CGRK00026828,CGRK00026694,CGRK00026545,CGRK00026371':'CGRK'+i,'2026/6/30','001'+String(i).padStart(4,'0'),'内部交易合成物料'+i,2,0.1695,0.34,0.3,'采购备注 '+i+'；完整保留规格及中文说明','CGDD上游订单'+i,999]);
  rows.push([...rows[0]],[...rows[1]]);
  rows.push(['合成供应商乙','合成采购组织甲','CGRK72','2026/6/29','00001','另一个供应商',2,1.23,2.46,2,'']);
  rows.push(['合成供应商甲','合成采购组织乙','CGRK73','2026/6/29','00001','另一个采购组织',10,1.23,12.3,10,'']);
  rows.push(['合成供应商甲','合成采购组织甲','CGRK74','2026/12/1','00001','年末入库',3,1.23,3.69,3,'跨年']);
  rows.push(['合成供应商甲','合成采购组织甲','CGRK75','2026/6/30','00002','负数入库转正',-1,10,-10,-10,'按上传类型记正数']);
 }else{
  rows.push(['合成供应商甲','合成采购组织甲','CGRK00026828,CGRK00026694,CGRK00026545,CGRK00026371','2026/6/30','0010000','与入库同编号仍不合并',1,0.1695,0.17,0.15,'退料记负数','CGDD上游订单',999]);
  rows.push(['合成供应商甲','合成采购组织甲','CGTL2','2026/6/30','00002','已是负数的退料',-2,0.1695,-0.34,-0.3,'']);
  rows.push(['合成供应商甲','合成采购组织甲','CGTL3','2026/6/30','00003','零数量零金额退料',0,1.23,0,0,'仍归采购退料']);
  rows.push(['合成供应商乙','合成采购组织甲','CGTL4','2026/6/29','00001','另一个供应商退料',1,1.23,1.23,1,'']);
  rows.push(['合成供应商丙','合成采购组织甲','CGTL5','2026/7/1','00002','仅退料分组',1,10,10,10,'']);
 }
 const aliases=kind==='receipt'?{业务日期:'入库日期',计价数量:'实收数量',实收数量:'应收数量'}:
  {业务日期:'申请日期',采购组织:'申请组织',计价数量:'申请退料数量',价税合计:'退料含税金额'};
 if(kind==='return')rows.push(['','','合计','','','',1,undefined,11.06]);
 return workbook(rows,headers.map(h=>aliases[h]||h));
}
const descriptor=(kind,bytes,name)=>({kind,book:X.read(bytes),fileName:name||({receipt:'采购入库单.xlsx',return:'采购退料单.xlsx'}[kind])});
(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8940/',hasReal=!!(process.env.QA_RECEIPT_SOURCE||process.env.QA_RETURN_SOURCE);
 if(process.env.QA_SOURCE)throw Error('请使用 QA_RECEIPT_SOURCE / QA_RETURN_SOURCE 分别指定来源');
 if(hasReal&&!/^http:\/\/(127\.0\.0\.1|localhost):/.test(base))throw Error('真实文件仅限本地验收');
 const receiptBytes=process.env.QA_RECEIPT_SOURCE?await fs.readFile(process.env.QA_RECEIPT_SOURCE):synthetic('receipt'),returnBytes=process.env.QA_RETURN_SOURCE?await fs.readFile(process.env.QA_RETURN_SOURCE):synthetic('return');
 const expected=C.parse([descriptor('receipt',receiptBytes),descriptor('return',returnBytes)]);
 const browser=await chromium.launch({headless:true,executablePath:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage({viewport:{width:1500,height:1000}}),errors=[];page.on('pageerror',e=>errors.push(e.message));await page.goto(base,{waitUntil:'networkidle'});
  await page.locator('.tool-tab[data-tool="internal-statement"]').click();const frame=page.frameLocator('iframe[data-tool="internal-statement"]');
  const upload=async(kind,bytes,name)=>{await frame.locator('#'+kind+'File:not([disabled])').setInputFiles({name:name||({receipt:'采购入库单.xlsx',return:'采购退料单.xlsx'}[kind]),mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:bytes});await frame.locator('#'+kind+'File:not([disabled])').waitFor();};
  const checkTotals=async result=>{const status=await frame.locator('#status').innerText();assert(status.includes(result.count+' 条明细'),status);assert(status.includes(C.amountText(result.amount)),status);assert.equal(await frame.locator('#statement option').count(),result.groups.length);};
  await upload('receipt',receiptBytes);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(C.parse([descriptor('receipt',receiptBytes)]));
  assert((await frame.locator('#receiptInfo').innerText()).includes('采购入库单.xlsx'));assert(/未/.test(await frame.locator('#returnInfo').innerText()));
  await frame.locator('#note').fill('首槽填写的备注');
  await upload('return',returnBytes);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(expected);
  assert.equal(await frame.locator('#note').inputValue(),'首槽填写的备注');await frame.locator('#note').fill('');
  assert((await frame.locator('#returnInfo').innerText()).includes('采购退料单.xlsx'));
  if(!hasReal){assert.equal(expected.count,81);assert.equal(expected.groups.length,5);assert.equal(expected.amount,'4119');assert.equal(expected.quantity,'155');const g=expected.groups[0];assert.equal(g.quantity,'142');assert.equal(g.deliveryAmount,'3448');assert.equal(g.returnAmount,'-51');assert.equal(g.amount,'3397');}
  const buyers=[...new Set(expected.groups.map(g=>g.buyer))];assert.equal(await frame.locator('#buyers .buyer').count(),buyers.length);
  const options=id=>frame.locator('#'+id+' option').evaluateAll(nodes=>nodes.map(n=>n.value));
  async function checkSelection(index,groups=expected.groups){
   const g=groups[index];assert.equal(await frame.locator('#reconcileDate').inputValue(),expectedDate(g.month));assert.equal(await frame.locator('#statement').inputValue(),String(index));
   for(const [id,v]of [['previewBuyer',g.buyer],['previewSupplier',g.supplier],['previewMonth',g.month]])assert.equal(await frame.locator('#'+id).inputValue(),v);
   assert.deepEqual(await options('previewBuyer'),[...new Set(groups.map(g=>g.buyer))]);
   assert.deepEqual(await options('previewSupplier'),[...new Set(groups.filter(r=>r.buyer===g.buyer).map(r=>r.supplier))]);
   assert.deepEqual(await options('previewMonth'),[...new Set(groups.filter(r=>r.buyer===g.buyer&&r.supplier===g.supplier).map(r=>r.month))]);
   assert.equal(await frame.locator('#previewContext').innerText(),`${g.buyer} / ${g.supplier} / ${g.month.slice(0,4)}年${Number(g.month.slice(5))}月`);
  }
  await checkSelection(0);assert.equal(await frame.locator('#receipts,#afterSales').count(),0);
  // Observe the actual model supplied to the renderer, not only selector labels.
  await frame.locator('body').evaluate(()=>{const draw=InternalStatementDocument.draw;InternalStatementDocument.draw=(model,p,canvas)=>{window.__lastStatementDraw={key:model.group.key,page:p,pages:model.pages.length,note:model.settings.note,date:model.settings.reconcileDate,sourceNumbers:model.group.items.map(item=>item.sourceNo),footerAligned:model.rows.filter(r=>r.sourceRow>=44&&r.sourceRow<=47).every(r=>r.objects[0].c===0&&r.objects[0].span===1&&r.objects[0].align==='left'&&r.objects[0].lines.length===1&&r.objects[1].c===1&&r.objects[1].align==='left')};return draw(model,p,canvas);};});
  async function checkDraw(index,p=0){const actual=await frame.locator('body').evaluate(()=>window.__lastStatementDraw);assert.equal(actual.key,expected.groups[index].key);assert.equal(actual.page,p);assert(actual.footerAligned);assert.deepEqual(actual.sourceNumbers,expected.groups[index].items.map(i=>i.sourceNo));assert.equal(actual.date,expectedDate(expected.groups[index].month));assert(await frame.locator('#preview').isVisible());assert.equal(await frame.locator('#pageInfo').innerText(),`第 ${p+1} / ${actual.pages} 页`);}
  for(const buyer of buyers){
   await frame.locator('#previewBuyer').selectOption(buyer);await checkSelection(expected.groups.findIndex(g=>g.buyer===buyer));
   for(const supplier of new Set(expected.groups.filter(g=>g.buyer===buyer).map(g=>g.supplier))){
    await frame.locator('#previewSupplier').selectOption(supplier);await checkSelection(expected.groups.findIndex(g=>g.buyer===buyer&&g.supplier===supplier));
    for(const month of new Set(expected.groups.filter(g=>g.buyer===buyer&&g.supplier===supplier).map(g=>g.month))){
     await frame.locator('#previewMonth').selectOption(month);const index=expected.groups.findIndex(g=>g.buyer===buyer&&g.supplier===supplier&&g.month===month);await checkSelection(index);await checkDraw(index);
     await frame.locator('#note').fill('分组手填-'+index);await frame.locator('#phone').fill('联系人-'+index);
    }
   }
  }
  for(let index=0;index<expected.groups.length;index++){
   await frame.locator('#statement').selectOption(String(index));await checkSelection(index);await checkDraw(index);
   assert.equal(await frame.locator('#note').inputValue(),'分组手填-'+index);assert.equal(await frame.locator('#phone').inputValue(),'联系人-'+index);
   assert.equal(await frame.locator('body').evaluate(()=>window.__lastStatementDraw.note),'分组手填-'+index);
   await frame.locator('#note').fill('');await frame.locator('#phone').fill('');
  }
  await frame.locator('#statement').selectOption('0');await frame.locator('#next').click();await checkDraw(0,1);
  await frame.locator('#previous').click();await checkDraw(0);await frame.locator('#next').click();
  await frame.locator('#statement').selectOption('1');await checkDraw(1);assert(await frame.locator('#previous').isDisabled());
  await frame.locator('#statement').selectOption('0');await checkDraw(0);
  await frame.locator('#invoiced').fill('金额异常');await frame.locator('#update').click();
  assert(await frame.locator('#preview').isHidden());assert.equal(await frame.locator('#pageInfo').innerText(),'');assert(await frame.locator('#next').isDisabled());
  assert(await frame.locator('#downloadAllPdf').isDisabled());
  assert((await frame.locator('#previewMessage').innerText()).includes('已开票欠款'));
  assert(await frame.locator('#preview').evaluate(c=>!c.getContext('2d').getImageData(0,0,c.width,c.height).data.some(v=>v!==0)),'失败时画布实际清空');
  await frame.locator('#statement').selectOption('1');await checkSelection(1);assert(await frame.locator('#preview').isHidden());
  await frame.locator('#statement').selectOption('0');await frame.locator('#invoiced').fill('');await frame.locator('#update').click();await checkDraw(0);
  // Switching saves the previous form even if an autofill did not emit input.
  await frame.locator('#note').evaluate(el=>{el.value='自动填充保留';});await frame.locator('#statement').selectOption('1');assert.equal(await frame.locator('#note').inputValue(),'');
  await frame.locator('#statement').selectOption('0');assert.equal(await frame.locator('#note').inputValue(),'自动填充保留');await frame.locator('#note').fill('');
  await frame.locator('#statement').selectOption(String(expected.groups.length-1));
  const out=process.env.QA_OUT;if(out)await fs.mkdir(out,{recursive:true});
  const result=[];
  for(const [b,buyer]of buyers.entries()){
   const groups=expected.groups.filter(g=>g.buyer===buyer);
   for(const format of ['xlsx','pdf']){
    const event=page.waitForEvent('download',{timeout:120000});await frame.locator('#buyers .buyer').nth(b).locator('button[data-format="'+format+'"]').click();const downloaded=await event;assert.equal(downloaded.suggestedFilename(),C.fileName(buyer,groups)+'.'+format);
    const output=await fs.readFile(await downloaded.path());if(out)await fs.writeFile(out+'/buyer-'+b+'.'+format,output);
    if(format==='xlsx'){
     const saved=X.read(output,{cellStyles:true,cellNF:true});assert.equal(saved.SheetNames.length,groups.length);
     for(const [index,g]of groups.entries()){
      const s=saved.Sheets[saved.SheetNames[index]];assert.equal(s.A1.v,buyer);assert.equal(s.A3.v,'对账日期：'+C.dateLabel(expectedDate(g.month)));assert(s.A4.v.includes(g.supplier));assert.deepEqual(Array.from({length:7},(_,c)=>s[X.utils.encode_col(c)+'5'].v),C.HEADERS);
      let r=6;const subtotals={};
      for(const isReturn of [false,true]){
       const start=r,key=isReturn?'return':'delivery';
       for(const item of g.items.filter(i=>i.isReturn===isReturn)){
        assert.equal(s['A'+r].v,item.sourceNo);assert.equal(s['A'+r].t,'s');assert.equal(s['B'+r].v,item.code);assert.equal(s['B'+r].z,'@');assert.equal(s['C'+r].v,item.name);assert.equal(s['D'+r].v,Number(item.price));assert.equal(s['D'+r].z,'0.00');assert.equal(s['D'+r].w,X.SSF.format('0.00',Number(item.price)));assert.equal(s['E'+r].v,Number(item.quantity));assert.equal(s['E'+r].z,'0.00');assert.equal(s['E'+r].w,X.SSF.format('0.00',Number(item.quantity)));assert.equal(s['F'+r].v,Number(C.amountText(item.amount)));assert.equal(s['F'+r].z,'0.00');assert.equal(s['G'+r].v,item.note);r++;
       }
       subtotals[key]=r;assert.equal(s['A'+r].v,isReturn?'采购退料合计':'采购入库合计');assert.equal(s['D'+r].v,'/');assert.equal(s['E'+r].v,Number(g[key+'Quantity']));assert.equal(s['F'+r].v,Number(C.amountText(g[key+'Amount'])));assert.equal(s['E'+r].z,'0.00');assert.equal(s['F'+r].z,'0.00');assert.equal(s['F'+r].f,start<r?`SUM(F${start}:F${r-1})`:'0');assert(s['!merges'].some(m=>m.s.r===r-1&&m.s.c===0&&m.e.c===2));r++;
      }
      for(let row=r;row<=r+3;row++)assert(s['!merges'].some(m=>m.s.r===row-1&&m.s.c===1&&m.e.c===3));const t=r+3;assert.equal(s['B'+r].v,0);assert.equal(s['B'+(r+1)].v,Number(C.amountText(g.deliveryAmount)));assert.equal(s['B'+(r+1)].f,`F${subtotals.delivery}`);assert.equal(s['B'+(r+2)].v,Number(C.amountText(g.returnAmount)));assert.equal(s['B'+(r+2)].f,`F${subtotals.return}`);assert.equal(s['B'+t].v,Number(C.amountText(g.amount)));assert.equal(s['B'+t].f,`B${r+1}+B${r+2}`);assert(s['!merges'].some(m=>m.s.r===0&&m.e.c===6));
      for(const cell of Object.values(s))if(cell?.t==='s'){assert(!/数量及金额合计|本期收款|售后异常费用/.test(cell.v));assert(!/CGDD上游订单/.test(cell.v));}

     }
    }else{
     const meta=await frame.locator('body').evaluate(async(_,data)=>{const pdf=await PDFLib.PDFDocument.load(Uint8Array.from(data));return {pages:pdf.getPageCount(),sizes:pdf.getPages().map(p=>[p.getWidth(),p.getHeight()])};},[...output]);assert(meta.pages>=groups.length);assert(meta.sizes.every(([w,h])=>Math.abs(w-595.28)<.01&&Math.abs(h-841.89)<.01));result.push({buyer,pages:meta.pages});
    }
   }
  }
  await frame.locator('#statement').selectOption('0');assert(await frame.locator('#balance').evaluate(el=>el.readOnly));assert(await frame.locator('#returns').evaluate(el=>el.readOnly));await frame.locator('#invoiced').fill('20');await frame.locator('#note').fill('本次手动备注');await frame.locator('#reconcileDate').fill('2027-02-12');await frame.locator('#update').click();assert(!((await frame.locator('#status').innerText()).startsWith('请核实')));
  await page.locator('.tool-tab[data-tool="funds"]').click();await page.locator('.tool-tab[data-tool="internal-statement"]').click();assert.equal(await frame.locator('#note').inputValue(),'本次手动备注');await frame.locator('#statement').selectOption('1');await frame.locator('#statement').selectOption('0');assert.equal(await frame.locator('#reconcileDate').inputValue(),'2027-02-12');
  const event=page.waitForEvent('download');await frame.locator('#buyers .buyer').first().locator('button[data-format="xlsx"]').click();const written=X.read(await fs.readFile(await(await event).path()));const s=written.Sheets[written.SheetNames[0]],t=expected.groups[0].items.length+11;assert.equal(s.A3.v,'对账日期：2027年2月12日');assert.equal(s['B'+(t-3)].v,0);assert.equal(s['B'+t].v,Number(C.amountText(expected.groups[0].amount)));assert.equal(s['A'+(t+7)].v,'备注：本次手动备注');
  // A failure after the first PDF must not trigger a partial ZIP download.
  const batchDownloads=[],onBatchDownload=d=>batchDownloads.push(d);page.on('download',onBatchDownload);
  await frame.locator('body').evaluate(()=>{window.__originalPdf=InternalStatementDocument.pdf;let calls=0;InternalStatementDocument.pdf=async(...args)=>{if(++calls===2)throw Error('合成 PDF 导出失败');return window.__originalPdf(...args);};});
  await frame.locator('#downloadAllPdf').click();await frame.locator('#status').filter({hasText:'生成失败：合成 PDF 导出失败'}).waitFor({timeout:120000});
  assert.equal(batchDownloads.length,0);assert(await frame.locator('#preview').isHidden());
  await frame.locator('body').evaluate(()=>{
   const original=window.__originalPdf;delete window.__originalPdf;window.__batchCalls=[];
   InternalStatementDocument.pdf=async(models,...rest)=>{const bytes=await original(models,...rest);const digest=await crypto.subtle.digest('SHA-256',bytes);window.__batchCalls.push({groups:models.map(m=>({key:m.group.key,buyer:m.group.buyer,supplier:m.group.supplier,amount:m.group.amount,count:m.group.items.length,date:m.settings.reconcileDate,note:m.settings.note})),pages:models.reduce((n,m)=>n+m.pages.length,0),sha:[...new Uint8Array(digest)].map(v=>v.toString(16).padStart(2,'0')).join('')});return bytes;};
  });
  await frame.locator('#statement').selectOption(String(expected.groups.length-1));
  const batchEvent=page.waitForEvent('download',{timeout:180000});await frame.locator('#downloadAllPdf').click();const batch=await batchEvent;
  assert.equal(batch.suggestedFilename(),'内部交易对账单-PDF.zip');assert.equal(batchDownloads.length,1);page.off('download',onBatchDownload);
  const archiveBytes=await fs.readFile(await batch.path()),archive=await JSZip.loadAsync(archiveBytes),names=C.statementFileNames(expected.groups),calls=await frame.locator('body').evaluate(()=>window.__batchCalls);
  assert.deepEqual(Object.keys(archive.files),names.map(n=>n+'.pdf'));assert.equal(calls.length,expected.groups.length);
  for(const [i,g]of expected.groups.entries()){
   assert.deepEqual(calls[i].groups,[{key:g.key,buyer:g.buyer,supplier:g.supplier,amount:g.amount,count:g.items.length,date:i===0?'2027-02-12':expectedDate(g.month),note:i===0?'本次手动备注':''}]);
   const bytes=await archive.file(names[i]+'.pdf').async('uint8array');assert.equal(createHash('sha256').update(bytes).digest('hex'),calls[i].sha);
   const pdf=await PDFDocument.load(bytes);assert.equal(pdf.getPageCount(),calls[i].pages);assert(pdf.getPages().every(p=>Math.abs(p.getWidth()-595.28)<.01&&Math.abs(p.getHeight()-841.89)<.01));
  }
  if(out)await fs.writeFile(out+'/batch.zip',archiveBytes);
  if(out){await fs.writeFile(out+'/preview.png',Buffer.from((await frame.locator('#preview').evaluate(canvas=>canvas.toDataURL('image/png'))).split(',')[1],'base64'));await frame.locator('#previewSection').scrollIntoViewIfNeeded();await page.screenshot({path:out+'/ui.png'});}
  // Replacing one source keeps the other source and matching manual fields, never appends old rows.
  await frame.locator('#statement').selectOption('0');
  const changedReceipt=X.read(synthetic('receipt'));changedReceipt.Sheets.Sheet1.G77.v=-2;changedReceipt.Sheets.Sheet1.I77.v=-20;
  const freshReceipt=Buffer.from(X.write(changedReceipt,{type:'buffer',bookType:'xlsx'})),freshReturn=synthetic('return');
  await upload('receipt',freshReceipt,'最新采购入库.xlsx');await frame.locator('#buyers button:not([disabled])').first().waitFor();
  const mixed=C.parse([descriptor('receipt',freshReceipt),descriptor('return',returnBytes)]);await checkTotals(mixed);
  if(!hasReal){assert.equal(await frame.locator('#note').inputValue(),'本次手动备注');assert.equal(await frame.locator('#reconcileDate').inputValue(),'2027-02-12');}
  assert((await frame.locator('#returnInfo').innerText()).includes('采购退料单.xlsx'));
  await upload('return',freshReturn,'最新采购退料.xlsx');await frame.locator('#buyers button:not([disabled])').first().waitFor();
  const freshExpected=C.parse([descriptor('receipt',freshReceipt),descriptor('return',freshReturn)]);assert.equal(freshExpected.amount,'5119');assert.equal(freshExpected.quantity,'156');await checkTotals(freshExpected);
  await upload('receipt',freshReceipt,'最新采购入库.xlsx');await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(freshExpected);
  await page.setViewportSize({width:390,height:844});await frame.locator('#receiptFile').scrollIntoViewIfNeeded();
  assert(await frame.locator('body').evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1),'手机宽度不挤出页面');
  await frame.locator('#previewBuyer').selectOption('合成采购组织乙');
  const currentGroups=(await frame.locator('#statement option').allTextContents()).map(label=>freshExpected.groups.find(g=>label===`${g.buyer} / ${g.supplier} / ${g.month}`));assert(currentGroups.every(Boolean));
  await checkSelection(currentGroups.findIndex(g=>g.buyer==='合成采购组织乙'),currentGroups);
  if(out){await frame.locator('#previewBuyer').scrollIntoViewIfNeeded();await page.screenshot({path:out+'/mobile.png'});}
  const invalid=X.utils.book_new();X.utils.book_append_sheet(invalid,X.utils.aoa_to_sheet([['无效表头']]),'Sheet1');
  await upload('return',Buffer.from(X.write(invalid,{type:'buffer',bookType:'xlsx'})),'错误文件.xlsx');
  assert((await frame.locator('#status').innerText()).startsWith('读取失败：'));assert(await frame.locator('#downloadSection').isHidden());assert(await frame.locator('#previewSection').isHidden());assert(await frame.locator('#downloadAllPdf').isDisabled());
  assert((await frame.locator('#receiptInfo').innerText()).includes('最新采购入库.xlsx'));assert((await frame.locator('#returnInfo').innerText()).includes('未成功引用'));
  await upload('return',freshReturn);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(freshExpected);
  // An empty source removes its previous details; a return-only workbook retains negative totals.
  await frame.locator('#statement').selectOption('0');await frame.locator('#note').fill('空表前备注');await frame.locator('#update').click();
  await upload('receipt',workbook([]),'无入库明细.xlsx');await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(C.parse([descriptor('return',freshReturn)]));
  await upload('return',workbook([]),'无退料明细.xlsx');assert(await frame.locator('#downloadSection').isHidden());assert(await frame.locator('#downloadAllPdf').isDisabled());
  await upload('return',freshReturn);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(C.parse([descriptor('return',freshReturn)]));assert.equal(await frame.locator('#note').inputValue(),'');
  // Refresh has no retained files; starting with return then receipt yields the same signed groups.
  await page.reload({waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="internal-statement"]').click();
  assert(await frame.locator('#downloadSection').isHidden());
  await upload('return',freshReturn);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(C.parse([descriptor('return',freshReturn)]));
  await upload('receipt',freshReceipt);await frame.locator('#buyers button:not([disabled])').first().waitFor();await checkTotals(freshExpected);
  assert.equal(await frame.locator('#note').inputValue(),'');
  assert.deepEqual(errors,[]);console.log(JSON.stringify({base,count:expected.count,groups:expected.groups.length,result,exports:true,batchPdfZip:names,failedBatchNoDownload:true,manualFields:true,defaultReconcileDate:true,switching:true,groupPreview:true,pagination:true,failedPreviewCleared:true,dualSources:true,signedAmounts:true,sourceOrder:true,emptySources:true,repeatedUpload:true,latestUpload:true,mobile:true,invalidUpload:true,errors}));
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
