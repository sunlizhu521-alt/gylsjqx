const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = path.resolve(__dirname, '..'), vendorRoot = process.env.QA_VENDOR_ROOT || root;
const X = require(path.join(vendorRoot, 'vendor/xlsx.full.min.js'));
const configured = new URL(process.env.QA_URL || 'https://quarter-budget.test/');
if (!configured.pathname.endsWith('/') && !configured.pathname.endsWith('.html')) configured.pathname += '/';
const appURL = new URL('quarter-budget.html', configured).href, origin = new URL(appURL).origin;
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const date = value => (Date.parse(value+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
const people = ['李奇','徐英','邢芳芳','操思敏','孙立柱'];
const scheduleHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','申请纸质单日期','是否申请纸质单','是否已付款'];
const ledgerHeaders = ['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清','预估付款时间'];
const budgetHeaders = ['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','已支付未支付','分类','跟单员'];
const manualHeaders = ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款时间','备注'];
const unsafeSupplier = '<img src=x onerror=alert(1)>';
const write = book => Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
function book(sheets) { const b=X.utils.book_new(); for(const [name,rows] of sheets) X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),name);return b; }
function ledger(missing=false) {
 return write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[
  [unsafeSupplier,'迈德斯特','FP001','货款甲',100,date('2026-12-10'),'否',0,'否'],
  ['供应商乙','迈德斯特','FP003','货款乙',missing?null:25,date('2026-12-20'),'否',0,'否']
 ]:[])]])));
}
function manual(year=2026,duplicate=true,extraRows=[]) {
 return write(book([['Sheet1',[manualHeaders,
  ['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP001','货款甲',100,date(year+'-12-10'),'普通手工付款仅对比'],
  ['正常付款-正常对账表','李奇','供应商乙','迈德斯特','FP003','货款乙',25,date(year+'-12-20'),''],
  ['正常付款-预估付款','李奇','多家供应商','迈德斯特','','合并预估',2000000,date(year+'-12-31'),'手工补充预估'],
  ...(duplicate?[['正常付款-正常对账表','邢芳芳','供应商丙','迈德斯特','','未来货款',10,date(year+'-12-15'),'此款为预估']]:[]),...extraRows
 ]]]));
}
const files = {
 negotiated:write(book([['谈判付款付款表付款节奏',[scheduleHeaders,
  ['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP001','货款甲',100,date('2026-12-10'),date('2026-11-30'),'是','否'],
  ['正常付款-谈判付款表','李奇','供应商甲','迈德斯特','FP002','下一期',50,date('2027-01-10'),date('2026-12-28'),'是','是']
 ]],['谈判付款',[['供应商','申请付款金额','谈判明细'],['旧原表不重复',999,'2026年12月10日-999']]],['付款进度整理',[['辅助表不导入']]]])),
 ledger:ledger(),
 budget:write(book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?[
  [date('2026-12-15'),'供应商丙','迈德斯特','未来货款',10,'未支付','',''],
  [date('2027-01-10'),'供应商丁','迈德斯特','跨年预估',5,'未支付','','']
 ]:[])]]))),
 manualBudget:manual()
};
async function upload(page,role,bytes=files[role],name=role+'.xlsx') {
 await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:mime,buffer:bytes});
 await page.waitForFunction(role=>!document.getElementById('reference-'+role).textContent.includes('正在读取'),role);
}
const ready = page=>page.locator('#download:not([disabled])').waitFor();
async function sources(page) { for(const role of ['negotiated','ledger','budget'])await upload(page,role); }
async function download(page,selector='#download') {
 const pending=page.waitForEvent('download');await page.locator(selector).click();const file=await pending,stream=await file.createReadStream(),chunks=[];
 for await(const chunk of stream)chunks.push(chunk);return {name:file.suggestedFilename(),book:X.read(Buffer.concat(chunks),{type:'buffer',cellNF:true})};
}
const detailHeaders = ['预估付款月份','分类','跟单员','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','付款时间','系统预算金额','手工预算金额','差异金额','核对结果','系统来源','手工来源','备注与处理依据','核对处理'];
const comparisonRows = page=>page.locator('#preview tr[data-comparison-key]');
const columnFilter = (page,index)=>page.locator('#preview [data-column-filter="'+index+'"]');
async function fixedTable(page) {
 assert.equal(await page.locator('#detail-title').innerText(),'付款明细核对');
 assert.equal(await page.locator('#preview table').getAttribute('aria-label'),'付款明细核对');
 assert.equal(await page.locator('#preview').getAttribute('aria-label'),'付款明细核对，可横向滚动查看预算对比');
 assert.deepEqual(await page.locator('#preview thead th .column-title').allTextContents(),detailHeaders);
 const columnControls=await page.locator('#preview [data-column-filter]').evaluateAll(elements=>elements.map(el=>({column:Number(el.dataset.columnFilter),tag:el.tagName,type:el.type,label:el.getAttribute('aria-label')})));
 assert.equal(columnControls.length,17);
 for(const [index,control]of columnControls.entries()){assert.equal(control.column,index);assert.equal(control.label,'筛选：'+detailHeaders[index]);assert.equal(control.tag,[0,1,2,3,4,12,16].includes(index)?'SELECT':'INPUT');if(control.tag==='INPUT')assert.equal(control.type,'search');}
 for(const filter of [page.locator('#filter-result'),columnFilter(page,12)])assert.deepEqual(await filter.locator('option').evaluateAll(elements=>elements.map(el=>[el.value,el.textContent])),[['','全部'],['一致','一致'],['不一致','不一致'],['待确认','待确认']],'核对结果两个筛选器固定为全部、一致、不一致、待确认');
 assert.equal(await page.locator('#classified-summary,#monthly-summary,#review-panel,#duplicate-review,#review-list,#other-review').count(),0,'旧汇总及独立核对区域实际删除');
 assert.equal(await page.locator('#preview table').count(),1);
 assert.equal(await page.locator('#preview td[rowspan]').count(),0,'每笔付款完整一行，不再跨行合并金额或来源');
 assert.equal(await page.locator('#preview .row-action details > summary').filter({hasText:/^备注与处理依据$/}).count(),0,'备注已单独显示为第16列');
 assert.equal(await page.locator('[data-action=merge-group]').count(),0);
 for(const choices of await page.locator('#preview [data-action=decision]').evaluateAll(elements=>elements.map(select=>[...select.options].filter(option=>!option.disabled).map(option=>[option.value,option.textContent]))))assert.deepEqual(choices,[['否','保留'],['是','删除（不计入预算）']]);
 for(const record of await page.locator('#preview tr[data-record-id]').evaluateAll(rows=>rows.map(row=>({id:row.dataset.recordId,count:row.cells.length,noteColumn:row.cells[15].classList.contains('row-notes'),actionLast:row.lastElementChild.classList.contains('row-action'),controls:[...row.querySelectorAll('[data-action]')].every(control=>row.lastElementChild.contains(control))})))){
  assert.equal(record.count,17);
  assert(record.noteColumn,'备注与处理依据独立位于第16格');
  assert(record.actionLast&&record.controls,'核对操作全部位于本行最后一格');
 }
}
async function uncomparedAmounts(page) {
 const rows=await page.locator('#preview tr[data-record-id]:not([data-comparison-key])').evaluateAll(elements=>elements.filter(el=>el.cells.length===17).map(el=>({id:el.dataset.recordId,supplier:el.cells[3].innerText.trim(),amount:el.cells[7].innerText,excluded:el.dataset.excluded,system:el.cells[9].innerText,manual:el.cells[10].innerText,difference:el.cells[11].innerText})));
 for(const row of rows){
  assert.equal(row.system,row.excluded==='是'?'0.00':row.amount,'未参与月份对比时显示本笔系统计入金额');
  assert.equal(row.manual,'');assert.equal(row.difference,'','没有手工对比时不虚构差额');
 }
 return rows;
}
async function combinedDetails(page,expectedTotal) {
 await fixedTable(page);
 assert.equal(await page.locator('#detail-panel #comparison-panel').count(),1);
 assert.equal(await page.locator('#comparison-preview,#comparison-totals table').count(),0);
 const comparison=await comparisonRows(page).evaluateAll(elements=>elements.map(el=>({record:el.hasAttribute('data-record-id'),excluded:el.dataset.excluded,cells:[...el.cells].map(cell=>cell.innerText),spans:[...el.cells].slice(9,15).map(cell=>cell.getAttribute('rowspan'))})));
 const rows=comparison.map(row=>row.cells);
 for(const row of comparison){
  assert.equal(row.cells.length,17);assert(row.spans.every(span=>span===null));
  if(row.record){assert.doesNotMatch(row.cells[6],/分组对比/);assert.equal(row.cells[9],row.excluded==='是'?'0.00':row.cells[7],'每笔系统对比金额只计本笔，已剔除为0');}
  else {assert.equal(row.cells[7],row.cells[10],'手工独有行展示该笔手工金额');assert.equal(row.cells[13],'');}
 }
 for(const count of await page.locator('#preview tbody tr').evaluateAll(elements=>elements.map(el=>el.cells.length)))assert.equal(count,17);
 await uncomparedAmounts(page);
 if(expectedTotal)assert.deepEqual([9,10,11].map(col=>rows.reduce((sum,row)=>sum+Math.round(Number(row[col].replaceAll(',',''))*100),0)),expectedTotal,'每笔金额只计算一次');
 return rows;
}
async function confirmDifferenceRows(page,includeManual=true) {
 const rows=await page.locator('#preview tbody tr').evaluateAll(elements=>elements.filter(el=>['金额差异','仅系统有','仅手工有','金额待核对'].includes(el.cells[12]?.textContent)).map(el=>({id:el.dataset.recordId||el.dataset.manualRecordId,manual:el.hasAttribute('data-manual-record-id')})));
 for(const row of rows){if(row.manual&&!includeManual)continue;const control=page.locator('#preview [data-action=decision][data-record-id="'+row.id+'"]');if(await control.count())await control.selectOption(row.manual?'是':'否');}
}
async function pendingFilterCount(page,count) {
 for(const filter of [page.locator('#filter-result'),columnFilter(page,12)]){
  await filter.selectOption('待确认');
  assert.equal(await page.locator('#visible-count').innerText(),String(count),'待确认只显示仍阻止下载的付款行');
  await page.locator('#reset-filters').click();
 }
}
async function exportFilterLockCheck(page) {
 const sourceCount=Number(await page.locator('#record-count').innerText());await page.locator('#filter-month').selectOption('2027-01');await columnFilter(page,6).fill('不存在的摘要');assert.equal(await page.locator('#visible-count').innerText(),'0');
 const choicesBeforeDownload=await page.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions);
 await page.evaluate(()=>{window.__quarterQAOriginalExport=window.QuarterBudgetExport;window.QuarterBudgetExport=Object.assign(async(...args)=>{await new Promise(resolve=>{window.__quarterQAReleaseExport=resolve;});return window.__quarterQAOriginalExport(...args);},window.QuarterBudgetExport);});
 const pendingFilteredDownload=download(page);await page.waitForFunction(()=>typeof window.__quarterQAReleaseExport==='function');
 await columnFilter(page,6).fill('');assert.equal(await page.locator('#visible-count').innerText(),'2');assert(await page.locator('#preview [data-action]').evaluateAll(elements=>elements.length>0&&elements.every(el=>el.disabled)),'导出时改筛选重新显示的核对控件仍禁用');assert(await page.locator('#download-monthly').isDisabled());
 await page.evaluate(()=>window.__quarterQAReleaseExport());const filteredDownload=await pendingFilteredDownload;await ready(page);await page.evaluate(()=>{window.QuarterBudgetExport=window.__quarterQAOriginalExport;delete window.__quarterQAOriginalExport;delete window.__quarterQAReleaseExport;});
 assert(await page.locator('#preview [data-action]').evaluateAll(elements=>elements.every(el=>!el.disabled)),'导出结束后恢复核对控件');assert.deepEqual(await page.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions),choicesBeforeDownload);assert.equal(X.utils.sheet_to_json(filteredDownload.book.Sheets.付款汇总明细,{header:1}).length,sourceCount+1,'空筛选结果不裁剪原下载数据');
 await page.locator('#reset-filters').click();
}
async function headerFilterChecks(page) {
 const totals=await page.locator('#comparison-totals').innerText(),summary=columnFilter(page,6),supplier=columnFilter(page,3);
 await summary.fill('仅在');await summary.pressSequentially('手工基准中');assert.equal(await summary.inputValue(),'仅在手工基准中');assert(await summary.evaluate(el=>el===document.activeElement),'逐字输入摘要筛选不丢焦点');
 assert.equal(await page.locator('#visible-count').innerText(),'1');assert.equal(await page.locator('#preview tr[data-manual-record-id]').count(),1);
 const manualRow=page.locator('#preview tr[data-manual-record-id]');await manualRow.locator('[data-action=reason]').fill('表头筛选下核对');await manualRow.locator('[data-action=reason]').dispatchEvent('change');
 assert.equal(await summary.inputValue(),'仅在手工基准中','编辑核对说明后保留表头筛选');assert.equal(await page.locator('#visible-count').innerText(),'1');assert.equal(await page.locator('#record-count').innerText(),'7');
 await page.locator('#reset-filters').click();assert.equal(await summary.inputValue(),'');
 const supplierOptions=await supplier.locator('option').allTextContents();assert.equal(supplierOptions.filter(label=>label===unsafeSupplier).length,1,'供应商下拉只列一次相同名称');await supplier.selectOption({label:'仅手工供应商'});assert.equal(await page.locator('#visible-count').innerText(),'1');await page.locator('#reset-filters').click();assert.equal(await supplier.inputValue(),'');
 for(const [index,query]of [[7,'2000000'],[9,'2,000,000.00'],[10,'2000000.00'],[5,'FP004'],[6,'第二笔'],[14,'第6行'],[15,'仅手工原始备注']]){
  await columnFilter(page,index).fill(query);assert.equal(await page.locator('#visible-count').innerText(),'1','按第'+(index+1)+'列文本或金额包含匹配');await page.locator('#reset-filters').click();
 }
 await columnFilter(page,8).fill('2026年12月20日');assert.equal(await page.locator('#visible-count').innerText(),'3','付款日期按显示日期筛选');await page.locator('#reset-filters').click();
 await columnFilter(page,13).fill('negotiated.xlsx');assert.equal(await page.locator('#visible-count').innerText(),'3','来源仅按对应来源列筛选');await page.locator('#reset-filters').click();
 await columnFilter(page,0).selectOption({label:'2026年12月'});await columnFilter(page,1).selectOption({label:'正常付款-正常对账表'});await columnFilter(page,2).selectOption({label:'李奇'});await columnFilter(page,4).selectOption({label:'迈德斯特'});
 assert.equal(await page.locator('#visible-count').innerText(),'2','表头多个下拉组合为AND，包含手工独有');await columnFilter(page,16).selectOption({label:'待核对（仅手工）'});assert.equal(await page.locator('#visible-count').innerText(),'1');await page.locator('#reset-filters').click();
 await columnFilter(page,11).fill('10.00');await columnFilter(page,12).selectOption({label:'不一致'});await columnFilter(page,5).fill('FP004');assert.equal(await page.locator('#visible-count').innerText(),'1');
 await page.locator('#filter-month').selectOption('2027-01');assert.equal(await page.locator('#visible-count').innerText(),'0','顶栏与表头筛选组合为AND');assert.equal(await page.locator('#preview tbody tr').count(),0);await fixedTable(page);
 assert.equal(await page.locator('#comparison-totals').innerText(),totals,'筛选不修改固定对比总额');
 assert(await page.locator('#download').isDisabled());assert(await page.locator('#download-monthly').isDisabled(),'仍有未确认手工差异，空筛选也不能解锁下载');
 await page.locator('#reset-filters').click();assert.equal(await page.locator('#filter-month').inputValue(),'');assert((await page.locator('#preview [data-column-filter]').evaluateAll(elements=>elements.map(el=>el.value))).every(value=>!value));assert.equal(await page.locator('#visible-count').innerText(),'8');
 if(process.env.QA_OUT){await page.locator('#preview').evaluate(el=>{el.scrollLeft=0;el.scrollTop=0;});await page.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-header-filters-desktop.png')});}
}
async function monthlyDownloadChecks(page) {
 const dialog=page.locator('#month-download-dialog'),options=page.locator('#month-download-options input[type=checkbox]');
 await page.locator('#download-monthly').click();assert(await dialog.isVisible());assert.deepEqual(await options.evaluateAll(elements=>elements.map(el=>el.value)),['2026-12','2027-01']);assert((await options.evaluateAll(elements=>elements.map(el=>el.checked))).every(Boolean));
 if(process.env.QA_OUT){const viewport=page.viewportSize();await dialog.screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-month-dialog-desktop.png')});await page.setViewportSize({width:390,height:844});assert((await dialog.boundingBox()).width<=390);assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));await dialog.screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-month-dialog-mobile.png')});await page.setViewportSize(viewport);}
 await page.locator('#month-download-none').click();assert(await page.locator('#month-download-confirm').isDisabled());await page.locator('#month-download-cancel').click();assert(await dialog.isHidden());
 await page.locator('#filter-month').selectOption('2026-12');await columnFilter(page,3).selectOption({label:'仅手工供应商'});assert.equal(await page.locator('#visible-count').innerText(),'1');
 const priorVersion=await page.evaluate(()=>{
  const date=new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date()),key='quarter-budget-export-versions';
  const previous=Number(JSON.parse(localStorage.getItem(key)||'{}')[date]||0)+5;
  localStorage.setItem(key+'-monthly-detail',JSON.stringify({[date]:previous}));return previous;
 });
 await page.locator('#download-monthly').click();assert.deepEqual(await options.evaluateAll(elements=>elements.filter(el=>el.checked).map(el=>el.value)),['2026-12'],'当前顶栏月份默认勾选，不以表头筛选裁剪导出');
 const december=await download(page,'#month-download-confirm');assert.match(december.name,/^季度预算整理-\d{4}-\d{2}-\d{2}_V\d+\.xlsx$/);assert.equal(Number(december.name.match(/_V(\d+)\.xlsx$/)[1]),priorVersion+1,'统一命名后继续较大的旧版下载序号');assert.deepEqual(december.book.SheetNames,['2026年12月']);assert(await dialog.isHidden());
 const decSheet=december.book.Sheets['2026年12月'],decRows=X.utils.sheet_to_json(decSheet,{header:1,defval:''});assert.deepEqual(decRows[0],[...detailHeaders,'备注']);assert.equal(decRows.length,7,'仅筛选一个供应商仍导出12月全部6行');
 const manualForecast=decRows.filter(row=>row[3]==='多家供应商');assert.equal(manualForecast.length,1,'手工预估记录按月下载保留且不重复');assert.equal(manualForecast[0][1],'正常付款-预估付款');assert.equal(manualForecast[0][7],2000000);assert.equal(manualForecast[0][9],2000000);assert.match(manualForecast[0][13],/manualBudget\.xlsx/);
 const manualIndex=decRows.findIndex(row=>row[3]==='仅手工供应商');assert(manualIndex>0);assert.deepEqual(decRows[manualIndex].slice(9,13),[0,99,-99,'仅手工有']);assert.match(String(decRows[manualIndex][16]),/剔除/,'手工独有差异经过明确剔除后才允许下载');
 const dateCell=decSheet['I'+(manualIndex+1)];assert.equal(dateCell.t,'n');assert.equal(dateCell.v,date('2026-12-20'));assert.equal(dateCell.z,'yyyy"年"mm"月"dd"日"','完整付款日期为原生日期而非文字');
 assert.equal(await columnFilter(page,3).inputValue(),'仅手工供应商');assert.equal(await page.locator('#filter-month').inputValue(),'2026-12');
 await page.locator('#download-monthly').click();await page.locator('#month-download-all').click();assert((await options.evaluateAll(elements=>elements.map(el=>el.checked))).every(Boolean));
 const multiple=await download(page,'#month-download-confirm');assert.equal(Number(multiple.name.match(/_V(\d+)\.xlsx$/)[1]),Number(december.name.match(/_V(\d+)\.xlsx$/)[1])+1,'两次按月下载连续递增版本');assert.deepEqual(multiple.book.SheetNames,['2026年12月','2027年1月']);assert.equal(X.utils.sheet_to_json(multiple.book.Sheets['2026年12月'],{header:1}).length,7);
 const janSheet=multiple.book.Sheets['2027年1月'],janRows=X.utils.sheet_to_json(janSheet,{header:1,defval:''});assert.equal(janRows.length,3,'只输出当前未筛选页面的1月行，不额外重建其他月的手工比较');assert.equal(janRows.slice(1).reduce((sum,row)=>sum+row[7],0),55);const monthOnly=janRows.findIndex(row=>row[3]==='供应商丁');assert(monthOnly>0);assert.equal(janSheet['I'+(monthOnly+1)].t,'n');assert.equal(janSheet['I'+(monthOnly+1)].w,'2027年01月10日','准确付款日期导出为原生日期');
 for(const sheet of Object.values(multiple.book.Sheets))for(const [address,cell]of Object.entries(sheet))if(/^[A-Z]+\d+$/.test(address))assert.equal(cell.f,undefined,'按月下载输出固定值');
 const full=await download(page);assert.match(full.name,/^季度预算整理-/);assert.equal(Number(full.name.match(/_V(\d+)\.xlsx$/)[1]),Number(multiple.name.match(/_V(\d+)\.xlsx$/)[1])+1,'整表与按月下载共用递增序号');
 await page.locator('#download-monthly').click();await page.locator('#month-download-none').click();assert(await page.locator('#month-download-confirm').isDisabled());await page.locator('#month-download-cancel').click();assert(await dialog.isHidden());await page.locator('#reset-filters').click();
}
async function detailScreenshots(page) {
 if(!process.env.QA_OUT)return;
 const dir=path.resolve(process.env.QA_OUT),preview=page.locator('#preview');
 await preview.evaluate(el=>{el.scrollTop=0;el.scrollLeft=0;});
 await page.locator('#detail-panel').screenshot({path:path.join(dir,'quarter-budget-detail-desktop.png')});
 await preview.evaluate(el=>{el.scrollLeft=el.scrollWidth;});
 await page.locator('#detail-panel').screenshot({path:path.join(dir,'quarter-budget-detail-desktop-comparison.png')});
 await page.setViewportSize({width:390,height:844});
 assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1),'表格不能撑宽手机页面');
 assert(await preview.evaluate(el=>el.scrollWidth>el.clientWidth));
 await columnFilter(page,3).scrollIntoViewIfNeeded();await columnFilter(page,3).selectOption({label:'供应商丙'});assert.equal(await page.locator('#visible-count').innerText(),'1');assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
 await page.locator('#detail-panel').screenshot({path:path.join(dir,'quarter-budget-header-filters-mobile.png')});await page.locator('#reset-filters').click();
 await preview.evaluate(el=>{el.scrollLeft=el.scrollWidth;});
 await page.locator('#detail-panel').screenshot({path:path.join(dir,'quarter-budget-detail-mobile.png')});
 await page.setViewportSize({width:1440,height:1000});await preview.evaluate(el=>{el.scrollLeft=0;});
}
// Historical merge choices are intentionally seeded through the real cache API.
// The current UI has no merge selector; these fixtures protect older saved reviews.
async function legacyCacheReview(page,operation={}) {
 const filters=await page.locator('#filter-month,#filter-category,#filter-status,#filter-excluded,#filter-result,[data-column-filter]').evaluateAll(elements=>elements.map(el=>({id:el.id,column:el.dataset.columnFilter,value:el.value})));
 const value=await page.evaluate(async operation=>{
  const saved=await QuarterBudgetCache.load(),inputs=Object.fromEntries(Object.entries(saved.files).map(([role,file])=>[role,{book:XLSX.read(file.bytes,{type:'array',cellStyles:true,cellNF:true,cellFormula:true,cellDates:false,sheetStubs:true}),filename:file.filename,fingerprint:file.fingerprint}]));
  const settings=saved.settings,result=QuarterBudgetCore.build(inputs,settings),groups=QuarterBudgetCore.duplicateReviewGroups(result),group=groups.find(item=>item.id===operation.groupId)||groups[0];
  if(Object.hasOwn(operation,'choice')){if(!group)throw Error('No historical duplicate group');settings.decisions=QuarterBudgetCore.applyDuplicateReviewDecision(result,settings.decisions,group.id,operation.choice);await QuarterBudgetCache.saveState(settings);}
  if(operation.clearId){delete settings.decisions[operation.clearId];await QuarterBudgetCache.saveState(settings);}
  return groups.map(item=>{
   const kept=QuarterBudgetCore.confirmedDuplicateRecord(item,settings.decisions),entries=item.records.map(record=>settings.decisions[record.id]);
   const choice=kept?'keep:'+kept.id:entries.every(entry=>!entry?.excluded&&!entry?.reason)?'':entries.every(entry=>entry?.excluded==='否'&&entry.reason)?'separate':'custom';
   return {id:item.id,supplier:item.records[0].supplier.trim(),amount:QuarterBudgetCore.formatMoney(item.cents),owners:[...new Set(item.records.map(record=>record.owner?.trim()||'未填写'))],months:[QuarterBudgetCore.monthLabel(item)],monthInferred:item.monthInferred,canMerge:item.canMerge,restriction:item.restriction,records:item.records.map(record=>record.id),choice};
  });
 },operation);
 if(Object.hasOwn(operation,'choice')||operation.clearId){await page.reload();await page.waitForFunction(()=>window.QuarterBudgetToolReady);for(const filter of filters){if(!filter.value)continue;const control=filter.column===undefined?page.locator('#'+filter.id):columnFilter(page,filter.column);if(await control.evaluate(el=>el.tagName==='SELECT')){if(await control.locator('option').evaluateAll((options,value)=>options.some(option=>option.value===value),filter.value))await control.selectOption(filter.value);}else await control.fill(filter.value);}}
 return value;
}
const legacyCacheGroups=page=>legacyCacheReview(page);
const legacyCacheChoose=(page,choice,groupId)=>legacyCacheReview(page,{choice,groupId});
const legacyCacheClearDecision=(page,clearId)=>legacyCacheReview(page,{clearId});
async function legacyCacheChoice(page,groupId){const groups=await legacyCacheGroups(page);return(groups.find(group=>group.id===groupId)||groups[0])?.choice||'';}
async function detailRecords(page,supplier,includeMerged=false) {
 const read=()=>page.locator('#preview tr[data-record-id]').evaluateAll((elements,supplier)=>elements.filter(el=>!supplier||el.cells[3].innerText.trim()===supplier).map(el=>({id:el.dataset.recordId,month:el.cells[0].innerText,paymentTime:el.cells[8].innerText,owner:el.cells[2].innerText,amount:el.cells[7].innerText,source:el.querySelector('.record-source')?.textContent||'',notes:el.cells[15].textContent+'\n'+el.lastElementChild.textContent,excluded:el.dataset.excluded,status:el.dataset.status})),supplier);
 const visible=await read();if(!includeMerged)return visible;
 const filter=page.locator('#filter-excluded'),previous=await filter.inputValue();
 await filter.selectOption('是');const excluded=await read();await filter.selectOption(previous);
 return [...new Map([...visible,...excluded].map(row=>[row.id,row])).values()];
}
const duplicateDetails=(page,includeMerged=false)=>detailRecords(page,'供应商丙',includeMerged);
async function restoreLegacyDuplicateChoice(page) {
 const groups=await legacyCacheGroups(page);assert.equal(groups.length,1);assert.deepEqual(groups[0].owners,['邢芳芳']);
 const details=await duplicateDetails(page);assert.equal(details.length,2);
 const kept=details.find(row=>!row.source.includes('manualBudget.xlsx'));assert(kept);
 await legacyCacheChoose(page,'keep:'+kept.id);await ready(page);
 assert.equal((await duplicateDetails(page)).length,1,'合并后只显示保留的一笔');
 for(const row of await duplicateDetails(page,true))assert.equal(row.excluded,row.id===kept.id?'否':'是');
 const merged=page.locator('#preview tr[data-record-id="'+kept.id+'"] details.merged-sources');assert.equal(await merged.count(),1);
 const confirmedRow=page.locator('#preview tr[data-record-id="'+kept.id+'"]');assert.equal(await confirmedRow.locator('[data-action=decision]').count(),1,'历史合并来源仍可选择保留或删除');assert.equal(await confirmedRow.locator('[data-action=reason]').count(),1);assert.equal(await confirmedRow.locator('[data-action=merge-group]').count(),0,'不再显示合并入口');
 assert.equal(await merged.locator('[data-source-record-id]').count(),2);
 const origin=await merged.textContent();assert.match(origin,/budget.xlsx/);assert.match(origin,/manualBudget.xlsx/);
 await merged.locator('summary').click();assert(await merged.evaluate(el=>el.open));await merged.locator('summary').click();
}
async function legacyDuplicateChoices(page) {
 const rows=await duplicateDetails(page);
 await legacyCacheChoose(page,'separate');await ready(page);assert((await duplicateDetails(page)).every(row=>row.excluded==='否'));
 for(const row of rows)assert((await page.locator('#preview tr[data-record-id="'+row.id+'"] [data-action=reason]').inputValue()).trim());
 await combinedDetails(page,[200014500,200013500,1000]);
 await legacyCacheChoose(page,'');assert(await page.locator('#download').isDisabled());
 const manual=rows.find(row=>row.source.includes('manualBudget.xlsx'));assert(manual);
 await legacyCacheChoose(page,'keep:'+manual.id);await ready(page);
 assert.equal((await duplicateDetails(page)).length,1);for(const row of await duplicateDetails(page,true))assert.equal(row.excluded,row.id===manual.id?'否':'是');
 await combinedDetails(page,[200013500,200013500,0]);
 await legacyCacheChoose(page,'');assert(await page.locator('#download').isDisabled());
}
async function reviewScreenshots(page) {
 const scroll=page.locator('#preview'),rows=await duplicateDetails(page),row=page.locator('#preview tr[data-record-id="'+rows[0].id+'"]'),select=row.locator('[data-action=decision]');
 await page.setViewportSize({width:390,height:844});assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));assert(await scroll.evaluate(el=>el.scrollWidth>el.clientWidth));
 await select.scrollIntoViewIfNeeded();const before=await scroll.evaluate(el=>el.scrollLeft);assert(before>0);await select.selectOption('否');
 await page.waitForFunction(({before})=>Math.abs(document.querySelector('#preview').scrollLeft-before)<2,{before});
 assert.equal(await select.inputValue(),'否');assert.equal(await page.locator('[data-action=merge-group]').count(),0);
 if(process.env.QA_OUT){fs.mkdirSync(process.env.QA_OUT,{recursive:true});await page.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-controls-mobile.png')});}
 await page.setViewportSize({width:1440,height:1000});await select.scrollIntoViewIfNeeded();
 if(process.env.QA_OUT)await page.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-controls-desktop.png')});
 await legacyCacheClearDecision(page,rows[0].id);assert(await page.locator('#download').isDisabled());
}
async function context(browser,storageDisabled=false) {
 const ctx=await browser.newContext({acceptDownloads:true});
 await ctx.route('**/*',route=>{
  const incoming=route.request(),url=new URL(incoming.url());
  if(url.origin!==origin||!['GET','HEAD'].includes(incoming.method()))return route.abort();
  if(process.env.QA_URL)return route.continue();
  const relative=decodeURIComponent(url.pathname).slice(1);if(relative.includes('..'))return route.abort();
  const local=path.join(root,relative),fallback=path.join(vendorRoot,relative),file=fs.existsSync(local)?local:fallback;
  if(!fs.existsSync(file)||!fs.statSync(file).isFile())return route.fulfill({status:404,body:''});
  return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});
 });
 if(storageDisabled)await ctx.addInitScript(()=>Object.defineProperty(window,'indexedDB',{get(){throw new Error('合成缓存禁用');}}));
 return ctx;
}
async function opened(ctx) { const page=await ctx.newPage();await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);return page; }
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
 try {
  const ctx=await context(browser),page=await opened(ctx),errors=[];page.on('pageerror',error=>errors.push(error.message));
  assert.equal(await page.locator('input[type=file]').count(),4);assert.equal(await page.locator('#mode,#evidenceFile,#existingFile').count(),0);
  assert(await page.locator('#download').isDisabled());
  await page.evaluate(()=>localStorage.setItem('funds-export-versions','{"2026-11-10":37}'));
  await sources(page);await ready(page);assert.equal(await page.locator('#record-count').innerText(),'5');
  assert.equal(await page.locator('#deleted-count').innerText(),'1');assert.equal(await page.locator('#preview img').count(),0);
  assert(await page.locator('#comparison-panel').isHidden());
  await fixedTable(page);
  const withoutManual=await uncomparedAmounts(page);assert.equal(withoutManual.length,5);assert.equal(withoutManual.reduce((sum,row)=>sum+Number(row.system.replaceAll(',','')),0),190,'未上传手工预算也显示全部系统金额');
  assert.equal((await detailRecords(page,unsafeSupplier))[0].paymentTime,'2026年12月10日','谈判来源显示实际付款日而非11月申请纸质单日');
  assert.equal((await detailRecords(page,'供应商乙'))[0].paymentTime,'2026年12月20日','正常台账显示本行应付时间');
  assert.equal((await detailRecords(page,'供应商丙'))[0].paymentTime,'2026年12月15日');
  assert.equal((await detailRecords(page,'供应商丁'))[0].paymentTime,'2027年01月10日');
  for(const value of ['一致','不一致']){await page.locator('#filter-result').selectOption(value);assert.equal(await page.locator('#visible-count').innerText(),'0','未上传手工预算不归入一致或不一致');await page.locator('#reset-filters').click();await columnFilter(page,12).selectOption(value);assert.equal(await page.locator('#visible-count').innerText(),'0');await page.locator('#reset-filters').click();}assert.equal(await page.locator('#visible-count').innerText(),'5');
  await page.locator('#reset-filters').click();assert.equal(await page.locator('#filter-result').inputValue(),'');
  await upload(page,'manualBudget');await page.locator('#comparison-panel:not([hidden])').waitFor();
  assert.equal(await page.locator('#budgetStartMonth').inputValue(),'2026-12','手工文件唯一月份自动成为预算起月');
  assert.equal(await page.locator('#record-count').innerText(),'7','手工普通付款仅对比，两个明确预估加入预算');
  assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#preview').innerText(),/供应商丙/);
  await columnFilter(page,6).fill('不存在的摘要');assert.equal(await page.locator('#visible-count').innerText(),'0');assert(await page.locator('#download').isDisabled());assert(await page.locator('#download-monthly').isDisabled(),'表头隐藏未处理问题不能解除任一下载门禁');await page.locator('#reset-filters').click();
  assert.match(await page.locator('#preview').innerText(),/多家供应商/);assert.doesNotMatch(await page.locator('#preview').innerText(),/普通手工付款仅对比/);
  assert.equal(await page.locator('#preview img').count(),0);
  const unresolvedComparison=await combinedDetails(page,[200014500,200013500,1000]);
  assert.deepEqual(unresolvedComparison.filter(row=>row[3]==='供应商丙'&&Number(row[9])!==0).map(row=>row[9]),['10.00','10.00'],'未确认的两笔也分别显示，不合成20元');
  await legacyCacheGroups(page);await legacyDuplicateChoices(page);await reviewScreenshots(page);
  await restoreLegacyDuplicateChoice(page);
  assert.equal(await page.locator('#record-count').innerText(),'7','来源总数保留全部原记录');assert.equal(await page.locator('#visible-count').innerText(),'6','合并后只显示一笔付款');
  const totals=await page.locator('#comparison-totals').innerText();assert.match(totals,/2,000,135\.00/);assert.match(totals,/0\.00/);
  await combinedDetails(page,[200013500,200013500,0]);await detailScreenshots(page);
  await page.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).settings.decisions).length===2);
  const confirmedBeforeFilter=await page.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions);
  await columnFilter(page,16).selectOption({label:'已确认保留'});assert.equal(await page.locator('#visible-count').innerText(),'1');assert.equal((await duplicateDetails(page)).length,1);await page.locator('#reset-filters').click();
  assert.deepEqual(await page.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions),confirmedBeforeFilter,'表头筛选不修改已缓存核对选择');
  assert.match(await comparisonRows(page).first().innerText(),/manualBudget.xlsx/);assert.match(await comparisonRows(page).first().innerText(),/2026年12月/);
  await page.locator('#filter-result').selectOption('一致');assert.equal(await page.locator('#visible-count').innerText(),'4');assert.equal(await comparisonRows(page).count(),4);
  assert.equal(await page.locator('#comparison-totals').innerText(),totals);
  await page.locator('#filter-result').selectOption('不一致');assert.equal(await page.locator('#visible-count').innerText(),'0','没有不一致时保留空结果及固定表头');await fixedTable(page);
  await page.locator('#filter-result').selectOption('');await page.locator('#filter-month').selectOption('2027-01');assert.equal(await page.locator('#visible-count').innerText(),'2');assert.equal(await comparisonRows(page).count(),0);
  await page.locator('#filter-result').selectOption('不一致');assert.equal(await page.locator('#visible-count').innerText(),'0','非对比月份仅在全部可见');
  await page.locator('#filter-month').selectOption('2026-12');assert.equal(await page.locator('#visible-count').innerText(),'0');
  await page.locator('#reset-filters').click();assert.equal(await page.locator('#filter-result').inputValue(),'');assert.equal(await page.locator('#visible-count').innerText(),'6');
  await page.locator('#filter-month').selectOption('2027-01');
  assert.equal(await page.locator('#visible-count').innerText(),'2');
  assert.equal(await comparisonRows(page).count(),0,'其他月份只显示付款明细');assert.equal(await page.locator('#comparison-totals').innerText(),totals);
  assert.deepEqual((await uncomparedAmounts(page)).map(row=>Number(row.system.replaceAll(',',''))).sort((a,b)=>a-b),[5,50],'其他月份按本笔金额显示系统预算');
  if(process.env.QA_OUT){await page.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});await page.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-uncompared-month.png')});}
  await page.locator('#reset-filters').click();await page.locator('#filter-excluded').selectOption('是');
  assert.equal(await page.locator('#visible-count').innerText(),'1');assert.equal(await comparisonRows(page).count(),0);
  assert.equal((await uncomparedAmounts(page))[0].system,'0.00','已剔除来源不再附上保留付款的对比金额');assert.equal(await page.locator('#comparison-totals').innerText(),totals);
  await page.locator('#filter-result').selectOption('不一致');assert.equal(await page.locator('#visible-count').innerText(),'0','没有对比关系的已剔除记录不算不一致');
  await page.locator('#reset-filters').click();
  await page.waitForFunction(async()=>{const c=await QuarterBudgetCache.load();return Object.keys(c.files).length===4&&Object.keys(c.settings.decisions).length===2;});
  const importedAt=await page.evaluate(async()=>(await QuarterBudgetCache.load()).files.manualBudget.importedAt);
  await page.reload();await page.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(page);
  assert.equal(await page.evaluate(async()=>(await QuarterBudgetCache.load()).files.manualBudget.importedAt),importedAt);
  assert.equal(await page.locator('#budgetStartMonth').inputValue(),'2026-12');assert.equal(await page.locator('#record-count').innerText(),'7');
  assert.match(await legacyCacheChoice(page),/^keep:/,'刷新恢复分组选择');
  const first=await download(page);assert.match(first.name,/_V1\.xlsx$/);
  assert.deepEqual(first.book.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比']);
  for(const name of first.book.SheetNames)for(const [address,cell]of Object.entries(first.book.Sheets[name]))if(/^[A-Z]+\d+$/.test(address))assert.equal(cell.f,undefined,'导出不保留公式');
  const detail=X.utils.sheet_to_json(first.book.Sheets.付款汇总明细,{header:1,defval:''});
  assert.equal(detail.length,8,'下载继续保留全部来源审核行');
  const added=detail.find(r=>r[1]==='多家供应商');assert.equal(added[5],2000000);assert.equal(added[9],'正常付款-预估付款');assert.match(added[8],/manualBudget.xlsx.*Sheet1.*第4行/);
  assert.equal(first.book.Sheets.付款汇总明细['!autofilter'].ref,first.book.Sheets.付款汇总明细['!ref']);
  assert.equal(JSON.parse(await page.evaluate(()=>localStorage.getItem('funds-export-versions')))['2026-11-10'],37);
  assert.match((await download(page)).name,/_V2\.xlsx$/);
  await exportFilterLockCheck(page);

  await page.locator('#budgetStartMonth').fill('');await page.locator('#budgetStartMonth').dispatchEvent('change');
  assert.equal(await page.locator('#budgetStartMonth').inputValue(),'');assert(await page.locator('#download').isDisabled());assert(await page.locator('#result').isHidden());assert.match(await page.locator('#status').innerText(),/请选择有效的预算起月/);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');assert(await page.locator('#download').isDisabled(),'重新填月份后不沿用旧重复确认');await restoreLegacyDuplicateChoice(page);
  await page.locator('#budgetStartMonth').fill('2030-12');await page.locator('#budgetStartMonth').dispatchEvent('change');
  await ready(page);assert.equal(await legacyCacheChoice(page),'','修改起月清除重复确认，但非对比月份不新增确认门槛');assert.equal((await detailRecords(page,'供应商丁'))[0].month,'2027年1月','更改预算起月不改变来源的完整日期月份');
  await page.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).settings.decisions).length===0);
  await columnFilter(page,3).selectOption({label:'供应商乙'});await columnFilter(page,6).fill('货款乙');
  await upload(page,'manualBudget',manual(2027,false),'changed-month.xlsx');
  assert.deepEqual(await page.locator('#preview [data-column-filter]').evaluateAll(elements=>elements.map(el=>el.value)),Array(17).fill(''),'替换来源文件清空表头条件：'+await page.locator('#status').innerText());
  assert.equal(await page.locator('#budgetStartMonth').inputValue(),'2030-12','替换手工文件不覆盖用户明确选月');
  await page.locator('#clear-manualBudget').click();await ready(page);assert(await page.locator('#comparison-panel').isHidden());
  await fixedTable(page);assert.equal(await comparisonRows(page).count(),0);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');await ready(page);

  await upload(page,'ledger',ledger(true),'missing-amount.xlsx');await page.locator('#result:not([hidden])').waitFor();
  assert.match(await page.locator('#filename-ledger').innerText(),/已读取/);assert.match(await page.locator('#reference-ledger').textContent(),/已读取/);assert(await page.locator('#download').isDisabled());
  await pendingFilterCount(page,1);
  const missingRow=(await detailRecords(page,'供应商乙'))[0];assert(missingRow);assert.notEqual(missingRow.amount,'0.00','空金额不能显示为零');assert.equal(missingRow.paymentTime,'2026年12月20日','空金额不影响同一行日期显示');
  assert.equal((await uncomparedAmounts(page)).find(row=>row.id===missingRow.id).system,'金额待核对');
  const missingId=missingRow.id,missing=page.locator('#preview tr[data-record-id="'+missingId+'"]');
  await missing.locator('[data-action=decision]').selectOption('是');assert(await page.locator('#download').isDisabled(),'缺金额剔除必须说明原因');
  await pendingFilterCount(page,1);
  assert.equal((await uncomparedAmounts(page)).find(row=>row.id===missingId).system,'0.00','缺金额记录剔除后系统计入为0');
  assert.equal(await page.locator('#preview tr[data-record-id="'+missingId+'"] [data-action=decision]').inputValue(),'是');
  await missing.locator('[data-action=reason]').fill('源表金额待补，本次明确不计');await missing.locator('[data-action=reason]').dispatchEvent('change');await ready(page);
  await pendingFilterCount(page,0);
  assert.equal(await page.locator('#preview tr[data-record-id="'+missingId+'"] [data-action=reason]').inputValue(),'源表金额待补，本次明确不计');
  await upload(page,'budget',Buffer.from('invalid excel content'),'broken.xlsx');
  await page.locator('#status').filter({hasText:'读取失败'}).waitFor();assert(await page.locator('#download').isDisabled());assert(await page.locator('#result').isHidden());
  await page.waitForFunction(async()=>{const c=await QuarterBudgetCache.load();return !c.files.budget&&Object.keys(c.settings.decisions).length===0;});
  await upload(page,'budget');await upload(page,'ledger');await ready(page);

  // A late old file must not overwrite the latest file or a month selected while reading.
  await page.evaluate(()=>{const original=File.prototype.arrayBuffer;File.prototype.arrayBuffer=function(){if(this.name==='delayed-old.xlsx')return new Promise(resolve=>{window.__releaseQuarterFile=async()=>resolve(await original.call(this));});return original.call(this);};});
  await page.locator('#manualBudgetFile').setInputFiles({name:'delayed-old.xlsx',mimeType:mime,buffer:manual(2029,false)});
  await page.waitForFunction(()=>typeof window.__releaseQuarterFile==='function');
  await page.locator('#budgetStartMonth').fill('2035-06');await page.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(page,'manualBudget',manual(2026,false),'latest.xlsx');await ready(page);await page.evaluate(()=>window.__releaseQuarterFile());
  await page.waitForFunction(async()=>(await QuarterBudgetCache.load()).files.manualBudget.filename==='latest.xlsx');
  assert.equal(await page.locator('#budgetStartMonth').inputValue(),'2035-06');assert.match(await page.locator('#filename-manualBudget').innerText(),/latest.xlsx/);assert.match(await page.locator('#reference-manualBudget').textContent(),/latest.xlsx/);
  await page.setViewportSize({width:390,height:844});assert(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1));
  assert(await page.locator('.uploads-scroll').evaluate(el=>el.scrollWidth<=el.clientWidth+1),'手机上传卡片按两列换行，不需横向滚动');
  assert.equal(await page.locator('.uploads').evaluate(el=>new Set([...el.children].map(card=>card.getBoundingClientRect().top)).size),2,'四个上传槽位在手机显示两行');
  if(process.env.QA_OUT){const dir=path.resolve(process.env.QA_OUT);assert(!dir.startsWith(root+path.sep)&&dir!==root);fs.mkdirSync(dir,{recursive:true});await page.evaluate(()=>{document.activeElement?.blur();document.querySelectorAll('.preview,.uploads-scroll').forEach(el=>{el.scrollLeft=0;el.scrollTop=0;});scrollTo(0,0);});await page.screenshot({path:path.join(dir,'quarter-budget-mobile.png'),fullPage:true});await page.setViewportSize({width:1440,height:1000});await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))));await page.screenshot({path:path.join(dir,'quarter-budget-desktop.png')});await page.locator('#comparison-panel').screenshot({path:path.join(dir,'quarter-budget-comparison.png')});}
  await page.locator('#clear-cache').click();await page.locator('#cache-status').filter({hasText:'已清空'}).waitFor();assert(await page.locator('#download').isDisabled());
  assert.deepEqual(await page.evaluate(async()=>Object.keys((await QuarterBudgetCache.load()).files)),[]);assert.deepEqual(errors,[]);await ctx.close();

  const groupedContext=await context(browser),grouped=await opened(groupedContext);grouped.on('pageerror',error=>errors.push(error.message));
  await grouped.locator('#budgetStartMonth').fill('2026-12');await grouped.locator('#budgetStartMonth').dispatchEvent('change');
  const multiple=write(book([['谈判付款付款表付款节奏',[scheduleHeaders,
   ['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP001','货款甲',100,date('2026-12-10'),date('2026-11-30'),'是','否'],
   ['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP004','货款甲第二笔',150,date('2026-12-20'),date('2026-12-14'),'是','否'],
   ['正常付款-谈判付款表','李奇','供应商甲','迈德斯特','FP002','下一期',50,date('2027-01-10'),date('2026-12-28'),'是','是']
  ]]]));
  await upload(grouped,'negotiated',multiple);await upload(grouped,'ledger');await upload(grouped,'budget');
  await upload(grouped,'manualBudget',manual(2026,false,[
   ['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP004','货款甲第二笔',140,date('2026-12-20'),'第二笔金额核对'],
   ['正常付款-正常对账表','李奇','仅手工供应商','迈德斯特','ONLY01','仅在手工基准中',99,date('2026-12-20'),'仅手工原始备注'],
   ['正常付款-正常对账表','李奇','一月手工供应商','迈德斯特','ONLY02','其他月份基准',19,date('2027-01-20'),'']
  ]));assert(await grouped.locator('#download').isDisabled(),'存在未确认的不一致记录时不可下载');
  await pendingFilterCount(grouped,3);
  await confirmDifferenceRows(grouped,false);assert(await grouped.locator('#download').isDisabled(),'系统差异已确认，手工独有尚待确认');
  await pendingFilterCount(grouped,1);
  await grouped.locator('#filter-result').selectOption('不一致');await columnFilter(grouped,12).selectOption('待确认');assert.equal(await grouped.locator('#visible-count').innerText(),'1','不一致与待确认组合只留下未确认的差异');assert.match(await comparisonRows(grouped).innerText(),/仅手工供应商/);await grouped.locator('#reset-filters').click();
  let groupedRows=await combinedDetails(grouped,[200028500,200036400,-7900]);
  const multipleRows=groupedRows.filter(row=>row[3]===unsafeSupplier).sort((a,b)=>Number(a[9])-Number(b[9]));assert.equal(multipleRows.length,2);
  assert.deepEqual(multipleRows.map(row=>row.slice(9,13)),[['100.00','100.00','0.00','一致'],['150.00','140.00','10.00','金额差异']],'同供应商两笔按OA逐笔对比，不共用250元合计');
  assert.deepEqual(multipleRows.map(row=>row[5]),['FP001','FP004']);assert.deepEqual(multipleRows.map(row=>row[6]),['货款甲','货款甲第二笔']);
  assert.match(multipleRows[0][13],/第2行/);assert.doesNotMatch(multipleRows[0][13],/第3行/);assert.match(multipleRows[1][13],/第3行/);assert.doesNotMatch(multipleRows[1][13],/第2行/);
  const onlyManual=groupedRows.find(row=>row[3]==='仅手工供应商');assert(onlyManual);assert.deepEqual(onlyManual.slice(9,12),['0.00','99.00','-99.00']);
  assert.equal(onlyManual[7],'99.00');assert.equal(onlyManual[8],'2026年12月20日','手工独有记录保留本笔付款时间');assert.equal(onlyManual[6],'仅在手工基准中');assert.match(onlyManual[15],/仅手工原始备注/);
  assert.equal(await grouped.locator('#preview tr[data-comparison-key]:not([data-record-id])').count(),1,'手工独有预算保留一行');
  assert(!groupedRows.some(row=>row[3]==='一月手工供应商'));assert.equal(await grouped.locator('#visible-count').innerText(),'8','显示条数包括手工独有行');
  const groupedTotals=await grouped.locator('#comparison-totals').innerText();
  await headerFilterChecks(grouped);
  await grouped.locator('#filter-result').selectOption('不一致');assert.equal(await grouped.locator('#visible-count').innerText(),'3');assert.deepEqual((await comparisonRows(grouped).evaluateAll(elements=>elements.map(el=>el.cells[12].textContent))).sort(),['金额差异','仅系统有','仅手工有'].sort(),'三类差异归入不一致，行内仍显示具体结果');
  await grouped.locator('#filter-result').selectOption('');await columnFilter(grouped,12).selectOption('不一致');assert.equal(await grouped.locator('#visible-count').innerText(),'3');await grouped.locator('#filter-result').selectOption('一致');assert.equal(await grouped.locator('#visible-count').innerText(),'0','两个核对结果筛选器组合为AND');await grouped.locator('#reset-filters').click();
  await grouped.locator('#filter-result').selectOption('不一致');await columnFilter(grouped,3).selectOption({label:'仅手工供应商'});assert.equal(await grouped.locator('#visible-count').innerText(),'1');assert.equal(await comparisonRows(grouped).count(),1);
  assert.match(await comparisonRows(grouped).innerText(),/仅手工供应商/);assert.equal(await grouped.locator('#comparison-totals').innerText(),groupedTotals);
  await columnFilter(grouped,3).selectOption({label:unsafeSupplier});assert.equal(await grouped.locator('#visible-count').innerText(),'1');assert.equal(await comparisonRows(grouped).count(),1);
  assert.equal(await comparisonRows(grouped).locator('td.comparison-cell').first().getAttribute('rowspan'),null);assert.equal(await comparisonRows(grouped).locator('td.comparison-cell').first().innerText(),'150.00');assert.equal(await grouped.locator('#comparison-totals').innerText(),groupedTotals);
  await grouped.locator('#filter-month').selectOption('2027-01');assert.equal(await grouped.locator('#visible-count').innerText(),'0');assert.equal(await comparisonRows(grouped).count(),0);
  await grouped.locator('#reset-filters').click();
  await grouped.locator('#filter-category').selectOption('正常付款-正常对账表');
  assert.match(await comparisonRows(grouped).allTextContents().then(text=>text.join('\n')),/仅手工供应商/,'分类筛选保留同分类手工独有分组');
  assert.equal(await grouped.locator('#visible-count').innerText(),'2');assert.equal(await grouped.locator('#comparison-totals').innerText(),groupedTotals);
  await grouped.locator('#reset-filters').click();await grouped.locator('#filter-status').selectOption('未支付');
  assert(!(await comparisonRows(grouped).allTextContents()).some(text=>text.includes('仅手工供应商')),'付款状态筛选不显示没有明细的组');
  assert.equal(await grouped.locator('#comparison-totals').innerText(),groupedTotals);
  await grouped.locator('#reset-filters').click();await grouped.locator('#filter-excluded').selectOption('否');
  assert(!(await comparisonRows(grouped).allTextContents()).some(text=>text.includes('仅手工供应商')),'是否剔除筛选不显示没有明细的组');
  await grouped.locator('#reset-filters').click();
  let manualOnlyRow=grouped.locator('#preview tr[data-manual-record-id]').filter({hasText:'仅手工供应商'});
  const manualOnlyId=await manualOnlyRow.getAttribute('data-manual-record-id');assert(manualOnlyId);
  await manualOnlyRow.locator('[data-action=reason]').fill('核对手工独有99元');await manualOnlyRow.locator('[data-action=reason]').dispatchEvent('change');
  assert.equal(await grouped.locator('#preview tr[data-record-id]').count(),7,'只填说明不会把手工预算加入系统');
  assert.equal(await manualOnlyRow.locator('td').nth(9).innerText(),'0.00');
  await grouped.waitForFunction(async id=>(await QuarterBudgetCache.load()).settings.decisions[id]?.reason==='核对手工独有99元',manualOnlyId);
  await grouped.reload();await grouped.waitForFunction(()=>window.QuarterBudgetToolReady);assert(await grouped.locator('#download').isDisabled(),'仅填写说明不能替代差异确认');
  manualOnlyRow=grouped.locator('#preview tr[data-manual-record-id]').filter({hasText:'仅手工供应商'});
  assert.equal(await manualOnlyRow.locator('[data-action=reason]').inputValue(),'核对手工独有99元');assert.equal(await grouped.locator('#record-count').innerText(),'7');
  await grouped.locator('#filter-result').selectOption('待确认');assert.equal(await grouped.locator('#visible-count').innerText(),'1');
  await manualOnlyRow.locator('[data-action=decision]').selectOption('否');await ready(grouped);
  assert.equal(await grouped.locator('#filter-result').inputValue(),'待确认','确认完成保留当前筛选');assert.equal(await grouped.locator('#visible-count').innerText(),'0','最后一笔确认后从待确认列表移除');assert(!(await grouped.locator('#download-monthly').isDisabled()),'最后一次确认同步解锁按月份下载');await grouped.locator('#reset-filters').click();await pendingFilterCount(grouped,0);
  const promotedRow=grouped.locator('#preview tr[data-record-id]').filter({has:grouped.locator('.record-source')}).filter({hasText:'仅手工供应商'});
  assert.equal(await promotedRow.getAttribute('data-record-id'),manualOnlyId);assert.equal(await promotedRow.getAttribute('data-excluded'),'否');
  assert.equal(await grouped.locator('#record-count').innerText(),'8');assert.equal(await manualOnlyRow.count(),0,'保留后只显示一条实际付款');
  assert.deepEqual((await promotedRow.locator('td').allTextContents()).slice(9,13),['99.00','99.00','0.00','一致']);
  assert.equal(await promotedRow.locator('td').nth(8).innerText(),'2026年12月20日','保留补入后不改写手工原付款时间');
  await combinedDetails(grouped,[200038400,200036400,2000]);
  const keptManualDownload=await download(grouped),keptManualDetails=X.utils.sheet_to_json(keptManualDownload.book.Sheets.付款汇总明细,{header:1,defval:''}).filter(row=>row[1]==='仅手工供应商');
  assert.equal(keptManualDetails.length,1);assert.equal(keptManualDetails[0][5],99);assert.equal(keptManualDetails[0][11],'否');
  assert.deepEqual(X.utils.sheet_to_json(keptManualDownload.book.Sheets.下月预算对比,{header:1,defval:''}).filter(row=>row[1]==='仅手工供应商').map(row=>row.slice(4,8)),[[99,99,0,'一致']]);
  await grouped.waitForFunction(async id=>(await QuarterBudgetCache.load()).settings.decisions[id]?.excluded==='否',manualOnlyId);
  await grouped.reload();await ready(grouped);assert.equal(await grouped.locator('#record-count').innerText(),'8');assert.equal(await promotedRow.count(),1,'刷新保留确认且不重复补入');
  await promotedRow.locator('[data-action=decision]').selectOption('是');await ready(grouped);
  assert.equal(await promotedRow.getAttribute('data-excluded'),'是');assert.deepEqual((await promotedRow.locator('td').allTextContents()).slice(9,13),['0.00','99.00','-99.00','仅手工有']);
  await combinedDetails(grouped,[200028500,200036400,-7900]);
  const excludedManualDownload=await download(grouped),excludedManualDetails=X.utils.sheet_to_json(excludedManualDownload.book.Sheets.付款汇总明细,{header:1,defval:''}).filter(row=>row[1]==='仅手工供应商');
  assert.equal(excludedManualDetails.length,1);assert.equal(excludedManualDetails[0][5],99);assert.equal(excludedManualDetails[0][11],'是');
  assert.deepEqual(X.utils.sheet_to_json(excludedManualDownload.book.Sheets.下月预算对比,{header:1,defval:''}).filter(row=>row[1]==='仅手工供应商').map(row=>row.slice(4,8)),[[0,99,-99,'仅手工有']],'剔除系统记录不删除手工比较基准');
  await grouped.locator('#filter-excluded').selectOption('是');assert.equal(await promotedRow.count(),1);assert.equal(await promotedRow.locator('td').nth(10).innerText(),'99.00');await grouped.locator('#reset-filters').click();
  await monthlyDownloadChecks(grouped);
  await legacyCacheClearDecision(grouped,manualOnlyId);assert(await grouped.locator('#download').isDisabled(),'撤销手工差异确认后重新阻止下载');
  await pendingFilterCount(grouped,1);
  assert.equal(await promotedRow.count(),0);assert.equal(await manualOnlyRow.count(),1);assert.equal(await grouped.locator('#record-count').innerText(),'7');
  await grouped.waitForFunction(async id=>!(await QuarterBudgetCache.load()).settings.decisions[id]?.excluded,manualOnlyId);
  await grouped.reload();await grouped.waitForFunction(()=>window.QuarterBudgetToolReady);assert(await grouped.locator('#download').isDisabled());assert.equal(await manualOnlyRow.count(),1);assert.equal(await grouped.locator('#record-count').innerText(),'7');
  await combinedDetails(grouped,[200028500,200036400,-7900]);
  await grouped.locator('#budgetStartMonth').fill('2027-01');await grouped.locator('#budgetStartMonth').dispatchEvent('change');assert(await grouped.locator('#download').isDisabled());
  groupedRows=await combinedDetails(grouped,[5500,1900,3600]);assert(groupedRows.every(row=>row[0]==='2027年1月'));assert(groupedRows.some(row=>row[3]==='一月手工供应商'));
  assert.equal(await grouped.locator('#preview tr[data-record-id]').count(),7,'换比较月份仍保留其他月份的付款明细');
  await confirmDifferenceRows(grouped);await ready(grouped);
  const groupedDownload=await download(grouped);assert.deepEqual(groupedDownload.book.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比']);
  const exportedDetails=X.utils.sheet_to_json(groupedDownload.book.Sheets.付款汇总明细,{header:1,defval:''});assert.equal(exportedDetails.length,9,'手工差异明确剔除后保留对应审核行');assert.equal(exportedDetails[0].length,13,'完整导出保留独立人工填写备注列');assert.equal(exportedDetails[0][12],'备注');
  await groupedContext.close();assert.deepEqual(errors,[]);

  const duplicateContext=await context(browser),duplicates=await opened(duplicateContext);duplicates.on('pageerror',error=>errors.push(error.message));
  const scheduleCases=[['多来源分期',10],['多来源分期',20],['同来源两笔',5],['同来源两笔',5],['零金额',0]];
  const ledgerCases=[['多来源分期',10],['多来源分期',20],['同来源两笔',5],['零金额',0]];
  await upload(duplicates,'negotiated',write(book([['谈判付款付款表付款节奏',[scheduleHeaders,...scheduleCases.map(([supplier,amount])=>['谈判付款-谈判付款表',supplier==='零金额'?'':'李奇',supplier,'迈德斯特','','同业务分期',amount,date('2026-12-10'),date('2026-11-30'),'是','否'])]]])));
  await upload(duplicates,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?ledgerCases.map(([supplier,amount])=>[supplier,'迈德斯特','','同业务分期',amount,date('2026-12-10'),'否',0,'否']):[])]]))));
  await upload(duplicates,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?[[date('2026-12-10'),'多来源分期','迈德斯特','同业务分期',10,'未支付','','']]:[])]]))));
  const zeroAmounts=(await uncomparedAmounts(duplicates)).filter(row=>row.supplier==='零金额');assert.equal(zeroAmounts.length,2);assert(zeroAmounts.every(row=>row.system==='0.00'),'合法零金额明确显示0.00');
  assert((await detailRecords(duplicates,'零金额')).every(row=>row.paymentTime==='2026年12月10日'),'零金额付款的日期保持原样');
  await columnFilter(duplicates,2).selectOption('@blank');assert.equal(await duplicates.locator('#visible-count').innerText(),'1');assert.equal((await detailRecords(duplicates,'零金额'))[0].owner,'');await duplicates.locator('#reset-filters').click();
  const multiRows=await legacyCacheGroups(duplicates);assert.equal(multiRows.length,4,'同业务不同金额分成独立核对行');
  const supplier=multiRows.filter(row=>row.supplier==='多来源分期');
  assert.deepEqual(supplier.map(row=>row.amount).sort(),['10.00','20.00']);assert.deepEqual(multiRows.find(row=>row.supplier==='零金额').owners.sort(),['未填写','李奇'].sort(),'来源跟单员不丢失');
  let confirmed=0;
  for(let index=0;index<multiRows.length;index++){
   const row=multiRows[index],keep=row.canMerge?row.records.map(id=>'keep:'+id):[];
   if(row.supplier==='同来源两笔'){
    assert.equal(keep.length,0,'同来源多笔不能快捷合并');await legacyCacheChoose(duplicates,'separate',row.id);
   }else{
    assert.equal(keep.length,row.supplier==='多来源分期'&&row.amount==='10.00'?3:2,'每个可合并来源均可选择保留');
    await legacyCacheChoose(duplicates,keep[keep.length-1],row.id);
   }
   confirmed++;if(confirmed<multiRows.length){await ready(duplicates);assert(!(await duplicates.locator('#download').isDisabled()),'未上传手工预算时重复提示不单独阻止下载');}
  }
  await ready(duplicates);
  const active=await duplicates.locator('#preview tr[data-record-id]').evaluateAll(rows=>rows.filter(row=>row.dataset.excluded==='否').map(row=>Number(row.cells[7].innerText.replaceAll(',',''))));
  assert.equal(active.reduce((sum,value)=>sum+value,0),45,'按组保留后金额正确，零金额仍保留一条');assert.equal(active.filter(value=>value===0).length,1);
  await legacyCacheChoose(duplicates,'',multiRows[0].id);await ready(duplicates);
  await duplicateContext.close();assert.deepEqual(errors,[]);

  const inferredContext=await context(browser),inferred=await opened(inferredContext);inferred.on('pageerror',error=>errors.push(error.message));
  const inferredSupplier='测试三来源同款',inferredSummary='2026.10月货款';
  await upload(inferred,'negotiated');
  await upload(inferred,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[[inferredSupplier,'迈德斯特','',inferredSummary,14892,'','否',0,'否','']]:[])]]))),'missing-month-ledger.xlsx');
  await upload(inferred,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?[[date('2026-12-01'),inferredSupplier+'\r','迈德斯特',inferredSummary,14892,'未支付','','']]:[])]]))),'missing-month-budget.xlsx');
  await upload(inferred,'manualBudget',write(book([['Sheet1',[manualHeaders,['正常付款-预估付款','李奇',inferredSupplier,'迈德斯特','',inferredSummary,14892,date('2026-12-12'),'此款为预估'],['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP001','货款甲',100,date('2026-12-10'),'']]]])),'missing-month-manual.xlsx');
  const inferredGroups=await legacyCacheGroups(inferred);assert.equal(inferredGroups.length,1,'同款唯一明确月份包含缺月份来源，三条只显示一组');
  assert.equal(inferredGroups[0].supplier,inferredSupplier);assert.deepEqual(inferredGroups[0].owners.sort(),['李奇','邢芳芳'].sort());assert(inferredGroups[0].months.includes('2026年12月'));
  assert.equal(inferredGroups[0].monthInferred,true);assert.equal(inferredGroups[0].records.length,3);
  const inferredRows=(includeMerged=false)=>detailRecords(inferred,inferredSupplier,includeMerged);
  let triplet=await inferredRows();assert.equal(triplet.length,3);
  const ledgerRow=triplet.find(row=>row.source.includes('missing-month-ledger.xlsx')),budgetRow=triplet.find(row=>row.source.includes('missing-month-budget.xlsx')),manualInferredRow=triplet.find(row=>row.source.includes('missing-month-manual.xlsx'));assert(ledgerRow&&budgetRow&&manualInferredRow);
  assert.equal(ledgerRow.month,'月份待核对','分组推定月份不能改写源记录月份');
  assert.equal(ledgerRow.paymentTime,'','空付款日期不因同组月份推定而补造');assert.equal(budgetRow.paymentTime,'2026年12月01日');assert.equal(manualInferredRow.paymentTime,'2026年12月12日');assert(await inferred.locator('#download').isDisabled(),'未确认的三笔仍须人工选择');
  assert.equal((await uncomparedAmounts(inferred)).find(row=>row.id===ledgerRow.id).system,'14,892.00','空月份原记录也直接显示系统金额');
  for(const blank of ['（空白）','(空白)']){await columnFilter(inferred,8).fill(blank);assert.equal(await inferred.locator('#visible-count').innerText(),'1');assert.equal((await inferredRows())[0].id,ledgerRow.id,'付款时间空白筛选只命中原空日期台账');await inferred.locator('#reset-filters').click();}
  await inferred.locator('#filter-month').selectOption('2026-12');assert(!(await inferredRows()).some(row=>row.id===ledgerRow.id),'未确认的空月份台账不擅自归入12月');await inferred.locator('#reset-filters').click();
  assert.equal(inferredGroups[0].records.length,3);assert.equal(inferredGroups[0].canMerge,true);assert.equal(await inferred.locator('[data-action=merge-group]').count(),0,'历史分组只用于恢复，不提供合并操作');
  for(const row of triplet)await inferred.locator('#preview tr[data-record-id="'+row.id+'"] [data-action=decision]').selectOption(row.id===ledgerRow.id?'否':'是');
  const perRecordLedger=inferred.locator('#preview tr[data-record-id="'+ledgerRow.id+'"]');
  await perRecordLedger.locator('[data-action=reason]').fill('逐笔核对，本次保留台账');await perRecordLedger.locator('[data-action=reason]').dispatchEvent('change');assert(await inferred.locator('#download').isDisabled(),'逐笔确认不能跳过缺日期校验');
  assert.equal(await legacyCacheChoice(inferred),'custom');assert.equal(await inferred.locator('[data-action=merge-group]').count(),0,'逐笔保留删除不产生合并控件');
  assert.equal(await perRecordLedger.getAttribute('data-comparison-key'),null,'编辑逐笔说明不会建立跨月份比较关系');assert.equal((await inferredRows()).length,3,'未选择合并时不折叠来源');
  assert.equal(await comparisonRows(inferred).filter({hasText:inferredSupplier}).count(),1);const manualUnbridged=await comparisonRows(inferred).filter({hasText:inferredSupplier}).locator('td').allTextContents();assert.deepEqual(manualUnbridged.slice(9,13),['0.00','14,892.00','-14,892.00','仅手工有']);
  assert.equal(await perRecordLedger.locator('[data-action=reason]').inputValue(),'逐笔核对，本次保留台账','仅填写说明不追加自动合并标记');
  await legacyCacheChoose(inferred,'keep:'+ledgerRow.id);assert(await inferred.locator('#download').isDisabled(),'金额合并一致仍需补填原空日期');assert.equal((await inferredRows()).length,1);assert.deepEqual((await perRecordLedger.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致'],'显式选择合并后才建立比较关系');
  await legacyCacheChoose(inferred,'');assert(await inferred.locator('#download').isDisabled());assert.equal((await inferredRows()).length,3);
  await pendingFilterCount(inferred,2);
  if(process.env.QA_OUT){await inferred.setViewportSize({width:1440,height:1000});await inferred.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-duplicate-missing-month.png')});}
  await inferred.locator('#filter-result').selectOption('待确认');await legacyCacheChoose(inferred,'keep:'+budgetRow.id);await ready(inferred);assert.equal(await inferred.locator('#visible-count').innerText(),'0','三来源合并只确认一次，待确认同步清空');await inferred.locator('#reset-filters').click();assert.equal((await inferredRows()).length,1);triplet=await inferredRows(true);
  const inferredSources=inferred.locator('#preview tr[data-record-id="'+budgetRow.id+'"] details.merged-sources');assert.equal(await inferredSources.count(),1);
  assert.equal(await inferredSources.locator('[data-source-record-id]').count(),3);
  for(const filename of ['missing-month-ledger.xlsx','missing-month-budget.xlsx','missing-month-manual.xlsx'])assert((await inferredSources.textContent()).includes(filename),'折叠保留全部三来源');
  assert.equal(triplet.filter(row=>row.excluded==='否').reduce((sum,row)=>sum+Number(row.amount.replaceAll(',','')),0),14892,'合并三来源只计入指定预算一笔');
  assert(triplet.every(row=>row.excluded===(row.id===budgetRow.id?'否':'是')));assert.equal(triplet.find(row=>row.id===ledgerRow.id).month,'月份待核对');
  await inferred.locator('#filter-excluded').selectOption('是');assert.equal((await uncomparedAmounts(inferred)).find(row=>row.id===ledgerRow.id).system,'0.00','空月份合并来源剔除后不重复计入');await inferred.locator('#filter-excluded').selectOption('');
  await inferred.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).settings.decisions).length===3);
  await inferred.reload();await inferred.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(inferred);
  assert.equal((await legacyCacheGroups(inferred)).length,1);assert.equal(await legacyCacheChoice(inferred),'keep:'+budgetRow.id,'刷新恢复同组三来源的合并选择');
  assert.equal((await inferredRows()).length,1);triplet=await inferredRows(true);assert.equal(triplet.length,3);assert(triplet.every(row=>row.excluded===(row.id===budgetRow.id?'否':'是')));assert.equal(triplet.find(row=>row.id===ledgerRow.id).month,'月份待核对');
  await legacyCacheChoose(inferred,'keep:'+ledgerRow.id);assert(await inferred.locator('#download').isDisabled(),'保留缺日期台账必须补填预计付款日期');
  const inferredDate=inferred.locator('[data-action=estimated-payment-date][data-record-id="'+ledgerRow.id+'"]');await inferredDate.fill('2026-12-25');await inferredDate.dispatchEvent('change');await ready(inferred);
  let ledgerKept=await inferredRows();assert.equal(ledgerKept.length,1);assert.equal(ledgerKept[0].id,ledgerRow.id);assert.equal(ledgerKept[0].month,'2026年12月');assert.equal(ledgerKept[0].paymentTime,'2026年12月25日','手填日期生效并同步付款月份');
  const ledgerPreview=inferred.locator('#preview tr[data-record-id="'+ledgerRow.id+'"]');
  assert.deepEqual((await ledgerPreview.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致']);
  assert.equal(await comparisonRows(inferred).filter({hasText:inferredSupplier}).count(),1,'已确认合并到台账的手工基准不残留第二行');assert.equal(await inferred.locator('#preview tr[data-manual-record-id]').count(),0);
  assert.match(await ledgerPreview.locator('td').nth(13).innerText(),/missing-month-ledger\.xlsx/);assert.match(await ledgerPreview.locator('td').nth(14).innerText(),/missing-month-manual\.xlsx/);
  assert.equal(await ledgerPreview.locator('details.merged-sources [data-source-record-id]').count(),3);
  const ledgerComparisonTotals=await inferred.locator('#comparison-totals').innerText();
  await inferred.locator('#filter-month').selectOption('2026-12');assert.equal((await inferredRows()).length,1,'补填日期后按生效月份筛选');
  assert.equal((await inferredRows())[0].paymentTime,'2026年12月25日');assert.deepEqual((await ledgerPreview.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致']);
  await columnFilter(inferred,8).fill('（空白）');assert.equal((await inferredRows()).length,0,'补填日期后不再命中空白付款日期');assert.equal(await inferred.locator('#comparison-totals').innerText(),ledgerComparisonTotals,'筛选不重算金额');
  await inferred.locator('#reset-filters').click();
  await ledgerPreview.locator('[data-action=reason]').fill('本周已复核，保留资金台账');await ledgerPreview.locator('[data-action=reason]').dispatchEvent('change');await ready(inferred);
  assert.equal(await legacyCacheChoice(inferred),'keep:'+ledgerRow.id,'编辑说明不解除已确认的合并');assert.equal(await comparisonRows(inferred).filter({hasText:inferredSupplier}).count(),1);assert.deepEqual((await ledgerPreview.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致']);
  const editedLedgerReason=await ledgerPreview.locator('[data-action=reason]').inputValue();assert.match(editedLedgerReason,/本周已复核，保留资金台账/);assert.match(editedLedgerReason,/人工确认同笔款项，仅保留：missing-month-ledger\.xlsx/);assert.doesNotMatch(editedLedgerReason,/仅保留：missing-month-budget\.xlsx/);assert.equal((editedLedgerReason.match(/人工确认同笔款项，仅保留：/g)||[]).length,1,'仅留当前选择标记，不保留历史自动说明');
  assert.doesNotMatch(await ledgerPreview.locator('.row-notes').innerText(),/仅保留：missing-month-budget\.xlsx/);
  await inferred.waitForFunction(async id=>{const d=(await QuarterBudgetCache.load()).settings.decisions[id];return d?.excluded==='否'&&d.reason.includes('本周已复核，保留资金台账');},ledgerRow.id);
  await inferred.reload();await inferred.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(inferred);
  assert.equal(await legacyCacheChoice(inferred),'keep:'+ledgerRow.id);ledgerKept=await inferredRows();assert.equal(ledgerKept.length,1);assert.equal(ledgerKept[0].paymentTime,'2026年12月25日');assert.equal(ledgerKept[0].month,'2026年12月');assert.equal(await inferredDate.inputValue(),'2026-12-25','刷新恢复手填日期');
  assert.deepEqual((await ledgerPreview.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致']);assert.equal(await comparisonRows(inferred).filter({hasText:inferredSupplier}).count(),1);
  assert.equal(await ledgerPreview.locator('[data-action=reason]').inputValue(),editedLedgerReason,'刷新保留人工说明与当前唯一合并标记');
  const ledgerKeptDownload=await download(inferred),ledgerKeptComparison=X.utils.sheet_to_json(ledgerKeptDownload.book.Sheets.下月预算对比,{header:1,defval:''}).filter(row=>String(row[1]).trim()===inferredSupplier),ledgerKeptDetails=X.utils.sheet_to_json(ledgerKeptDownload.book.Sheets.付款汇总明细,{header:1,defval:''}).filter(row=>String(row[1]).trim()===inferredSupplier);
  assert.deepEqual(ledgerKeptComparison.map(row=>row.slice(4,8)),[[14892,14892,0,'一致']]);assert.equal(ledgerKeptDetails.length,3,'导出仍保留三来源审核行');
  const ledgerKeptActive=ledgerKeptDetails.filter(row=>row[11]==='否');assert.equal(ledgerKeptActive.length,1);assert.equal(ledgerKeptActive[0][0],'2026年12月','导出使用手填日期对应月份');assert.equal(ledgerKeptActive[0][5],14892);const fullLedgerCells=Object.values(ledgerKeptDownload.book.Sheets.付款汇总明细).filter(cell=>cell?.w==='2026年12月25日');assert.equal(fullLedgerCells.length,1);assert.equal(fullLedgerCells[0].t,'n');assert.match(ledgerKeptActive[0][8],/missing-month-ledger\.xlsx/);
  await inferred.locator('#filter-month').selectOption('2026-12');await inferred.locator('#download-monthly').click();assert.deepEqual(await inferred.locator('#month-download-options input[type=checkbox]').evaluateAll(elements=>elements.filter(el=>el.checked).map(el=>el.value)),['2026-12']);
  const datedMonthly=await download(inferred,'#month-download-confirm');assert.deepEqual(datedMonthly.book.SheetNames,['2026年12月']);const datedMonthlyRows=X.utils.sheet_to_json(datedMonthly.book.Sheets['2026年12月'],{header:1,defval:''});assert.deepEqual(datedMonthlyRows[0],[...detailHeaders,'备注']);assert.equal(datedMonthlyRows.length,3,'按月下载折叠三来源且保留本月其他付款');const datedLedger=datedMonthlyRows.filter(row=>row[3]===inferredSupplier);assert.equal(datedLedger.length,1);assert.equal(datedLedger[0][0],'2026年12月');const datedLedgerIndex=datedMonthlyRows.indexOf(datedLedger[0])+1;assert.equal(datedMonthly.book.Sheets['2026年12月']['I'+datedLedgerIndex].w,'2026年12月25日');assert.equal(datedMonthly.book.Sheets['2026年12月']['I'+datedLedgerIndex].t,'n');assert.deepEqual(datedLedger[0].slice(9,13),[14892,14892,0,'一致']);await inferred.locator('#reset-filters').click();
  if(process.env.QA_OUT){await inferred.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});await inferred.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-keep-undated-ledger.png')});}
  await legacyCacheChoose(inferred,'keep:'+budgetRow.id);await ready(inferred);assert.equal((await inferredRows())[0].paymentTime,'2026年12月01日');assert.equal(await comparisonRows(inferred).filter({hasText:inferredSupplier}).count(),1,'改选来源后对应关系同步更新');
  const reselectedBudgetReason=await inferred.locator('#preview tr[data-record-id="'+budgetRow.id+'"] [data-action=reason]').inputValue();assert.match(reselectedBudgetReason,/人工确认同笔款项，仅保留：missing-month-budget\.xlsx/);assert.doesNotMatch(reselectedBudgetReason,/仅保留：missing-month-ledger\.xlsx/);assert.equal((reselectedBudgetReason.match(/人工确认同笔款项，仅保留：/g)||[]).length,1);
  await inferred.locator('#filter-excluded').selectOption('是');const excludedLedgerReason=await ledgerPreview.locator('[data-action=reason]').inputValue();assert.match(excludedLedgerReason,/本周已复核，保留资金台账/,'改选仅更新自动标记，不丢人工备注');assert.doesNotMatch(excludedLedgerReason,/仅保留：missing-month-ledger\.xlsx/);await inferred.locator('#reset-filters').click();
  await legacyCacheChoose(inferred,'');assert(await inferred.locator('#download').isDisabled());
  triplet=await inferredRows();assert(triplet.every(row=>row.excluded==='否'),'重置恢复全部三条原记录');
  for(const row of triplet)assert.equal(await inferred.locator('#preview tr[data-record-id="'+row.id+'"] [data-action=decision]').inputValue(),'','重置清除三条逐笔确认');
  await inferred.waitForFunction(async id=>{const d=(await QuarterBudgetCache.load()).settings.decisions;return Object.keys(d).length===1&&d[id]?.estimatedPaymentDate==='2026-12-25'&&!d[id]?.excluded&&!d[id]?.reason;},ledgerRow.id);
  await inferredContext.close();assert.deepEqual(errors,[]);

  const quietContext=await context(browser),quiet=await opened(quietContext);quiet.on('pageerror',error=>errors.push(error.message));
  await upload(quiet,'negotiated');await upload(quiet,'ledger');
  await upload(quiet,'budget',write(book(people.slice(0,4).map(person=>[person,[[...budgetHeaders,'对公付款0A流程号'],...(person==='邢芳芳'?[[date('2027-01-10'),unsafeSupplier,'迈德斯特','货款甲',100,'未支付','','','FP001']]:[])]]))),'nonblocking-budget.xlsx');await ready(quiet);
  const quietRecord=(await detailRecords(quiet,unsafeSupplier)).find(row=>row.source.includes('nonblocking-budget.xlsx'));assert(quietRecord);
  const quietPreview=quiet.locator('#preview tr[data-record-id="'+quietRecord.id+'"]');
  assert.match(quietRecord.notes,/付款依据月份不同/,'核对说明移至本笔最后一格，原有付款依据提示保留');
  await fixedTable(quiet);
  await quietPreview.locator('[data-action=decision]').selectOption('否');
  const afterQuiet=(await detailRecords(quiet,unsafeSupplier)).find(row=>row.id===quietRecord.id);assert.equal(afterQuiet.amount,quietRecord.amount);assert.equal(afterQuiet.status,quietRecord.status);
  await legacyCacheClearDecision(quiet,quietRecord.id);assert.equal(await quietPreview.locator('[data-action=decision]').inputValue(),'');
  await quietPreview.locator('[data-action=decision]').selectOption('是');assert.equal(await quietPreview.count(),1,'非合并剔除行仍显示在付款明细');
  assert.equal(await quietPreview.getAttribute('data-excluded'),'是');await ready(quiet);
  assert.equal((await uncomparedAmounts(quiet)).find(row=>row.id===quietRecord.id).system,'0.00','有金额记录剔除后也显示系统计入0');
  await columnFilter(quiet,16).selectOption({label:'已剔除'});assert.equal(await quiet.locator('#visible-count').innerText(),'1');assert.equal((await detailRecords(quiet))[0].id,quietRecord.id,'核对处理筛选只匹配当前状态，不匹配其他行未选择的剔除选项');await quiet.locator('#reset-filters').click();
  await upload(quiet,'manualBudget',write(book([['Sheet1',[manualHeaders,['正常付款-正常对账表','李奇','手工缺金额测试','迈德斯特','BAD01','无系统记录的金额异常',null,date('2026-12-10'),'']]]])),'manual-missing-only.xlsx');
  assert(await quiet.locator('#download').isDisabled());assert(await quiet.locator('#download-monthly').isDisabled());assert.match(await quiet.locator('#detail-issues').innerText(),/金额/);
  await quiet.locator('#filter-result').selectOption('不一致');await columnFilter(quiet,3).selectOption({label:'手工缺金额测试'});assert.equal(await comparisonRows(quiet).count(),1);assert.equal(await quiet.locator('#preview tr[data-record-id]').count(),0);assert.equal(await comparisonRows(quiet).locator('td').nth(12).innerText(),'金额待核对','金额异常归入不一致但保留具体提示');
  const missingManual=quiet.locator('#preview tr[data-manual-record-id]').filter({hasText:'手工缺金额测试'});
  await missingManual.locator('[data-action=reason]').fill('金额缺失暂不纳入系统');await missingManual.locator('[data-action=reason]').dispatchEvent('change');
  await missingManual.locator('[data-action=decision]').selectOption('是');
  assert(await quiet.locator('#download').isDisabled(),'剔除手工空金额不能绕过手工基准金额校验');assert.match(await quiet.locator('#detail-issues').innerText(),/金额/);
  const excludedMissingManual=quiet.locator('#preview tr[data-record-id]').filter({hasText:'手工缺金额测试'});assert.equal(await excludedMissingManual.getAttribute('data-excluded'),'是');
  assert.equal(await excludedMissingManual.locator('td').nth(9).innerText(),'0.00');assert.match(await excludedMissingManual.locator('td').nth(10).innerText(),/待核对/);
  await quiet.locator('#filter-result').selectOption('待确认');assert.equal(await excludedMissingManual.count(),1,'已选剔除但手工基准金额仍缺失时继续列入待确认');assert.match(await quiet.locator('#detail-issues').innerText(),/金额/,'待确认筛选仍显示无记录ID的全局金额错误');
  await quiet.locator('#filter-result').selectOption('一致');assert.equal(await quiet.locator('#visible-count').innerText(),'0');assert(await quiet.locator('#download').isDisabled());assert(await quiet.locator('#download-monthly').isDisabled());assert.match(await quiet.locator('#detail-issues').innerText(),/金额/,'筛选不能隐藏无明细ID的全局阻塞错误');
  await quietContext.close();assert.deepEqual(errors,[]);

  const proofContext=await context(browser),proof=await opened(proofContext);proof.on('pageerror',error=>errors.push(error.message));
  await upload(proof,'negotiated');
  await upload(proof,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[['付款凭据测试','迈德斯特','','同款付款',100,date('2026-12-10'),'否',100,'是']]:[])]]))),'proof-ledger.xlsx');
  await upload(proof,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?[1,2].map(()=>[date('2026-12-10'),'付款凭据测试','迈德斯特','同款付款',100,'待核对','','']):[])]]))),'proof-budget.xlsx');
  await legacyCacheChoose(proof,'separate');await ready(proof);
  const proofRecord=(await detailRecords(proof,'付款凭据测试')).find(row=>row.source.includes('proof-budget.xlsx'));assert(proofRecord);
  const proofRow=proof.locator('#preview tr[data-record-id="'+proofRecord.id+'"]'),evidence=proofRow.locator('[data-action=evidence]');
  assert.equal(await evidence.count(),1,'付款凭据选择保留在本笔操作列');assert.equal(await proofRow.getAttribute('data-status'),'待核对');
  const proofValues=await evidence.locator('option').evaluateAll(options=>options.map(option=>option.value).filter(Boolean));assert(proofValues.length>0);
  await evidence.selectOption(proofValues[0]);assert.equal(await proofRow.getAttribute('data-status'),'已支付');assert.equal(await evidence.inputValue(),proofValues[0]);
  await proof.waitForFunction(async({id,value})=>(await QuarterBudgetCache.load()).settings.matches[id]===value,{id:proofRecord.id,value:proofValues[0]});
  await evidence.selectOption('');assert.equal(await proofRow.getAttribute('data-status'),'待核对');
  await proof.waitForFunction(async id=>!(await QuarterBudgetCache.load()).settings.matches[id],proofRecord.id);await ready(proof);
  await proofContext.close();assert.deepEqual(errors,[]);

  const remarkContext=await context(browser),remark=await opened(remarkContext);remark.on('pageerror',error=>errors.push(error.message));
  const remarkSupplier='备注预估核对测试供应商';
  await upload(remark,'negotiated',write(book([['谈判付款付款表付款节奏',[scheduleHeaders]]])),'remark-schedule.xlsx');
  await upload(remark,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[
   [remarkSupplier,'迈德斯特','FP-XH001','2026.10月货款',221760,date('2026-12-10'),'否',0,'否'],
   [remarkSupplier,'迈德斯特','','配件款',14820,date('2026-12-10'),'否',0,'否']
  ]:[])]]))),'remark-ledger.xlsx');
  await upload(remark,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders]]))),'remark-budget.xlsx');
  await upload(remark,'manualBudget',write(book([['Sheet1',[manualHeaders,
   ['正常付款-正常对账表','李奇',remarkSupplier,'迈德斯特','FP-XH001','2026.10月货款',221760,date('2026-12-10'),''],
   ['正常付款-正常对账表','李奇',remarkSupplier,'迈德斯特','','配件款',14820,date('2026-12-10'),'上周五没登记，此款为预估']
  ]]])),'remark-manual.xlsx');await ready(remark);
  assert.equal(await remark.locator('#record-count').innerText(),'2','备注触发的预估已唯一对应台账，不增加第三笔系统记录');
  assert.equal(await remark.locator('#preview [data-action=merge-group]').count(),0,'唯一对应台账后不要求再次合并');
  const remarkRows=(await combinedDetails(remark,[23658000,23658000,0])).sort((a,b)=>Number(a[9].replaceAll(',',''))-Number(b[9].replaceAll(',','')));assert.equal(remarkRows.length,2);
  assert(remarkRows.every(row=>row[1]==='正常付款-正常对账表'&&row[12]==='一致'));
  assert.deepEqual(remarkRows.map(row=>row.slice(9,12)),[['14,820.00','14,820.00','0.00'],['221,760.00','221,760.00','0.00']],'236580保留总额，两笔分别对比');
  assert.deepEqual(remarkRows.map(row=>row[6]),['配件款','2026.10月货款']);
  assert.match(remarkRows[0][13],/第3行/);assert.doesNotMatch(remarkRows[0][13],/第2行/);assert.match(remarkRows[1][13],/第2行/);assert.doesNotMatch(remarkRows[1][13],/第3行/);
  assert.deepEqual((await detailRecords(remark,remarkSupplier)).map(row=>Number(row.amount.replaceAll(',',''))).sort((a,b)=>a-b),[14820,221760]);
  assert((await detailRecords(remark,remarkSupplier)).every(row=>row.source.includes('remark-ledger.xlsx')),'两笔系统记录均保留台账来源');
  await remark.locator('#filter-result').selectOption('一致');assert.equal(await remark.locator('#visible-count').innerText(),'2');assert.equal(await comparisonRows(remark).count(),2);
  await remark.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).files).length===4);
  await remark.reload();await remark.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(remark);
  await combinedDetails(remark,[23658000,23658000,0]);assert.equal(await remark.locator('#record-count').innerText(),'2');assert.equal(await remark.locator('#preview [data-action=merge-group]').count(),0);
  await remark.locator('#filter-result').selectOption('一致');assert.equal(await remark.locator('#visible-count').innerText(),'2');
  if(process.env.QA_OUT){await remark.setViewportSize({width:1440,height:1000});await remark.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});await remark.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-remark-ledger-match.png')});}
  const remarkDownload=await download(remark);assert.deepEqual(remarkDownload.book.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比']);
  const remarkExport=X.utils.sheet_to_json(remarkDownload.book.Sheets.下月预算对比,{header:1,defval:''}),remarkPayments=remarkExport.filter(row=>row[1]===remarkSupplier).sort((a,b)=>a[4]-b[4]);
  assert.equal(remarkPayments.length,2);assert(remarkPayments.every(row=>row[3]==='正常付款-正常对账表'));assert.deepEqual(remarkPayments.map(row=>row.slice(4,8)),[[14820,14820,0,'一致'],[221760,221760,0,'一致']]);
  assert.deepEqual(remarkExport.find(row=>row[1]==='合计').slice(4,7),[236580,236580,0]);
  const remarkDetail=X.utils.sheet_to_json(remarkDownload.book.Sheets.付款汇总明细,{header:1,defval:''});assert.equal(remarkDetail.length,3);assert.equal(remarkDetail.slice(1).reduce((sum,row)=>sum+row[5],0),236580);
  for(const sheet of Object.values(remarkDownload.book.Sheets))for(const [address,cell]of Object.entries(sheet))if(/^[A-Z]+\d+$/.test(address))assert.equal(cell.f,undefined);
  await remarkContext.close();assert.deepEqual(errors,[]);

  const subjectContext=await context(browser),subjectSplit=await opened(subjectContext);subjectSplit.on('pageerror',error=>errors.push(error.message));
  const subjectRows=[
   ['主体简称测试','瑞朗德','RLD001',10,'2026-12-10'],
   ['主体公司全称测试','河北瑞朗德医疗器械科技有限公司','RLD002',20,'2026-12-11'],
   ['主体集团全称测试','河北瑞朗德医疗器械科技集团有限公司','RLD003',30,'2026-12-12'],
   ['供应商名含瑞朗德但主体不同','迈德斯特','RLD004',40,'2026-12-13'],
   ['瑞朗德次月付款','瑞朗德','RLD005',50,'2027-01-10'],
   ['瑞朗德已删除记录','瑞朗德','RLD006',60,'2026-12-14']
  ];
  await subjectSplit.locator('#budgetStartMonth').fill('2026-12');await subjectSplit.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(subjectSplit,'negotiated',write(book([['谈判付款付款表付款节奏',[scheduleHeaders]]])),'subject-schedule.xlsx');
  await upload(subjectSplit,'ledger',write(book(people.map(person=>['对账明细-'+person,[[...ledgerHeaders,'备注'],...(person==='李奇'?subjectRows.map(([supplier,subject,oa,amount,paymentDate])=>[supplier,subject,oa,'分主体合成货款',amount,date(paymentDate),'否',0,'否','','来源备注-'+oa]):[])]]))),'subject-ledger.xlsx');
  await upload(subjectSplit,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders]]))),'subject-budget.xlsx');
  await upload(subjectSplit,'manualBudget',write(book([['Sheet1',[manualHeaders,...subjectRows.filter(row=>row[2]!=='RLD006').map(([supplier,subject,oa,amount,paymentDate])=>['正常付款-正常对账表','李奇',supplier,subject,oa,'分主体合成货款',amount,date(paymentDate),'手工基准备注-'+oa])]]])),'subject-manual.xlsx');assert(await subjectSplit.locator('#download').isDisabled(),'仅系统有的删除样本仍需明确核对');
  const subjectDeleted=subjectSplit.locator('#preview tr[data-record-id]').filter({hasText:'瑞朗德已删除记录'}),subjectKept=subjectSplit.locator('#preview tr[data-record-id]').filter({hasText:'主体简称测试'});
  await subjectDeleted.locator('[data-action=reason]').fill('不计入预算，保留核对痕迹');await subjectDeleted.locator('[data-action=reason]').dispatchEvent('change');await subjectDeleted.locator('[data-action=decision]').selectOption('是');
  await subjectKept.locator('[data-action=reason]').fill('本月明确保留');await subjectKept.locator('[data-action=reason]').dispatchEvent('change');await subjectKept.locator('[data-action=decision]').selectOption('否');await ready(subjectSplit);
  const subjectFull=await download(subjectSplit),subjectSheetNames=['付款汇总明细','付款预算汇总','下月预算对比','2026年12月-瑞朗德','2027年1月-瑞朗德'];assert.deepEqual([...subjectFull.book.SheetNames].sort(),subjectSheetNames.sort());
  const subjectFullDetails=['付款汇总明细','2026年12月-瑞朗德','2027年1月-瑞朗德'].flatMap(name=>{
   const sheet=subjectFull.book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''});assert.equal(rows[0].length,13);assert.equal(rows[0][6],'付款时间');assert.equal(rows[0][12],'备注');assert.equal(sheet['!autofilter'].ref,sheet['!ref']);
   for(const [index,row]of rows.slice(1).entries()){const cell=sheet['G'+(index+2)],source=subjectRows.find(source=>source[2]===row[3]);assert(source);assert.equal(cell.t,'n');assert.equal(cell.w,source[4].replace(/^(\d{4})-(\d{2})-(\d{2})$/,'$1年$2月$3日'));assert.match(row[8],new RegExp('来源备注-'+row[3]));}
   if(name==='付款汇总明细')assert.deepEqual(rows.slice(1).map(row=>row[3]),['RLD004'],'供应商名称含瑞朗德不影响按付款主体分表');
   else assert(rows.slice(1).every(row=>row[2].includes('瑞朗德')));
   return rows.slice(1);
  });
  assert.deepEqual(subjectFullDetails.map(row=>row[3]).sort(),subjectRows.map(row=>row[2]).sort(),'完整下载分表后各来源恰好一行');assert.equal(subjectFullDetails.filter(row=>row[11]!=='是').reduce((sum,row)=>sum+row[5],0),150);
  assert.equal(subjectFullDetails.find(row=>row[3]==='RLD001')[12],'本月明确保留');const deletedFull=subjectFullDetails.find(row=>row[3]==='RLD006');assert.equal(deletedFull[11],'是');assert.equal(deletedFull[12],'');assert.match(deletedFull[8],/不计入预算，保留核对痕迹/);
  const subjectTotals=X.utils.sheet_to_json(subjectFull.book.Sheets.付款预算汇总,{header:1,defval:''}).filter(row=>row[0]==='合计');assert.equal(subjectTotals.length,2);assert.equal(subjectTotals[0][2],150);assert.equal(subjectTotals[1][1],150,'全下载汇总仍覆盖全部主体');
  const subjectComparison=X.utils.sheet_to_json(subjectFull.book.Sheets.下月预算对比,{header:1,defval:''});assert.deepEqual(subjectComparison.find(row=>row[1]==='合计').slice(4,7),[100,100,0]);assert.equal(subjectComparison.filter(row=>row[1]&&row[1]!=='供应商名称'&&row[1]!=='合计').length,4);
  await subjectSplit.locator('#filter-month').selectOption('2026-12');await subjectSplit.locator('#download-monthly').click();assert.deepEqual(await subjectSplit.locator('#month-download-options input:checked').evaluateAll(elements=>elements.map(el=>el.value)),['2026-12']);
  const subjectMonth=await download(subjectSplit,'#month-download-confirm');assert.deepEqual([...subjectMonth.book.SheetNames].sort(),['2026年12月','2026年12月-瑞朗德']);
  const subjectMonthRows=subjectMonth.book.SheetNames.flatMap(name=>{const sheet=subjectMonth.book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''});assert.deepEqual(rows[0],[...detailHeaders,'备注']);for(const [index,row]of rows.slice(1).entries()){assert.equal(sheet['I'+(index+2)].t,'n');assert.match(row[15],new RegExp('来源备注-'+row[5]));}return rows.slice(1);});
  assert.deepEqual(subjectMonthRows.map(row=>row[5]).sort(),['RLD001','RLD002','RLD003','RLD004','RLD006']);assert.equal(subjectMonthRows.reduce((sum,row)=>sum+row[9],0),100);assert.equal(subjectMonthRows.find(row=>row[5]==='RLD001')[17],'本月明确保留');assert.match(subjectMonthRows.find(row=>row[5]==='RLD006')[16],/剔除|删除/);
  await subjectSplit.locator('#download-monthly').click();await subjectSplit.locator('#month-download-all').click();const subjectAllMonths=await download(subjectSplit,'#month-download-confirm');assert.deepEqual([...subjectAllMonths.book.SheetNames].sort(),['2026年12月','2026年12月-瑞朗德','2027年1月-瑞朗德']);
  const subjectAllRows=subjectAllMonths.book.SheetNames.flatMap(name=>X.utils.sheet_to_json(subjectAllMonths.book.Sheets[name],{header:1,defval:''}).slice(1));assert.deepEqual(subjectAllRows.map(row=>row[5]).sort(),subjectRows.map(row=>row[2]).sort());assert.equal(subjectAllRows.reduce((sum,row)=>sum+row[9],0),150);
  for(const workbook of [subjectFull.book,subjectMonth.book,subjectAllMonths.book])for(const sheet of Object.values(workbook.Sheets))for(const [address,cell]of Object.entries(sheet))if(/^[A-Z]+\d+$/.test(address))assert.equal(cell.f,undefined);
  await subjectContext.close();assert.deepEqual(errors,[]);

  const individualContext=await context(browser),individual=await opened(individualContext);individual.on('pageerror',error=>errors.push(error.message));
  const individualSupplier='逐笔金额测试供应商';
  await individual.locator('#budgetStartMonth').fill('2026-12');await individual.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(individual,'negotiated',write(book([['谈判付款付款表付款节奏',[scheduleHeaders]]])),'individual-schedule.xlsx');
  await upload(individual,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[
   [individualSupplier,'迈德斯特','ONLYSYS01','第一笔货款',591517.5,date('2026-12-10'),'否',0,'否'],
   [individualSupplier,'迈德斯特','ONLYSYS02','第二笔配件款',15000,date('2026-12-20'),'否',0,'否']
  ]:[])]]))),'individual-ledger.xlsx');
  await upload(individual,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders]]))),'individual-budget.xlsx');
  await upload(individual,'manualBudget',write(book([['Sheet1',[manualHeaders]]])),'individual-manual.xlsx');assert(await individual.locator('#download').isDisabled(),'仅系统有也属于需确认的不一致');await confirmDifferenceRows(individual);await ready(individual);
  const individualRows=(await combinedDetails(individual,[60651750,0,60651750])).sort((a,b)=>Number(a[9].replaceAll(',',''))-Number(b[9].replaceAll(',','')));
  assert.equal(individualRows.length,2);assert(individualRows.every(row=>row[3]===individualSupplier));
  assert.deepEqual(individualRows.map(row=>row[8]),['2026年12月20日','2026年12月10日'],'日期与不同金额的原始行逐笔对应');
  assert.deepEqual(individualRows.map(row=>[row[7],...row.slice(9,13)]),[['15,000.00','15,000.00','0.00','15,000.00','仅系统有'],['591,517.50','591,517.50','0.00','591,517.50','仅系统有']],'同供应商不同金额各占完整一行，不显示606517.50合计代替单笔');
  assert.match(individualRows[0][13],/第3行/);assert.doesNotMatch(individualRows[0][13],/第2行/);assert.match(individualRows[1][13],/第2行/);assert.doesNotMatch(individualRows[1][13],/第3行/);
  assert(individualRows.every(row=>row[14]===''));await individual.locator('#filter-result').selectOption('不一致');assert.equal(await individual.locator('#visible-count').innerText(),'2');
  if(process.env.QA_OUT){await individual.setViewportSize({width:1440,height:1000});await individual.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});await individual.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-per-payment-only-system.png')});}
  const individualDownload=await download(individual),individualExport=X.utils.sheet_to_json(individualDownload.book.Sheets.下月预算对比,{header:1,defval:''}).filter(row=>row[1]===individualSupplier).sort((a,b)=>a[4]-b[4]);
  assert.deepEqual(individualExport.map(row=>row.slice(4,8)),[[15000,0,15000,'仅系统有'],[591517.5,0,591517.5,'仅系统有']]);
  await individualContext.close();assert.deepEqual(errors,[]);

  const pendingSubjectContext=await context(browser),pendingSubject=await opened(pendingSubjectContext);pendingSubject.on('pageerror',error=>errors.push(error.message));
  const pendingSupplier='主体待核对逐笔测试供应商';
  await pendingSubject.locator('#budgetStartMonth').fill('2026-12');await pendingSubject.locator('#budgetStartMonth').dispatchEvent('change');
  await upload(pendingSubject,'negotiated',write(book([['谈判付款付款表付款节奏',[scheduleHeaders,
   ['正常付款-谈判付款表','李奇',pendingSupplier,'待核对','未提交OA','待核对',311234,date('2026-12-25'),date('2026-12-14'),'是','否']
  ]]])),'pending-subject-schedule.xlsx');
  await upload(pendingSubject,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders]]))),'pending-subject-ledger.xlsx');
  await upload(pendingSubject,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders]]))),'pending-subject-budget.xlsx');
  const pendingManual=day=>write(book([['Sheet1',[manualHeaders,
   ['正常付款-谈判付款表','李奇',pendingSupplier,'待核对','未提交OA','待核对',311234,date('2026-12-'+day),'手工原记录']
  ]]]));
  await upload(pendingSubject,'manualBudget',pendingManual('25'),'pending-subject-manual.xlsx');await ready(pendingSubject);
  const pendingRows=await combinedDetails(pendingSubject,[31123400,31123400,0]);assert.equal(pendingRows.length,1,'主体都待核对但同日同款双向唯一时只显示一条对比');
  assert.equal(pendingRows[0][3],pendingSupplier);assert.equal(pendingRows[0][4],'待核对','对比匹配不推定付款主体');assert.equal(pendingRows[0][8],'2026年12月25日');
  assert.deepEqual(pendingRows[0].slice(9,13),['311,234.00','311,234.00','0.00','一致']);assert.match(pendingRows[0][13],/pending-subject-schedule\.xlsx/);assert.match(pendingRows[0][14],/pending-subject-manual\.xlsx/);
  assert.equal(await pendingSubject.locator('#record-count').innerText(),'1');assert.equal(await pendingSubject.locator('#visible-count').innerText(),'1');
  assert.equal(await pendingSubject.locator('#preview tr[data-manual-record-id]').count(),0,'已对应手工记录不再提供补入系统入口');
  assert.equal(await pendingSubject.locator('#preview [data-action=merge-group]').count(),0,'只合并比较展示，不新增需合并的系统付款');
  const pendingDownload=await download(pendingSubject),pendingDetails=X.utils.sheet_to_json(pendingDownload.book.Sheets.付款汇总明细,{header:1,defval:''}),pendingComparison=X.utils.sheet_to_json(pendingDownload.book.Sheets.下月预算对比,{header:1,defval:''});
  assert.equal(pendingDetails.length,2);assert.equal(pendingDetails[1][2],'待核对');assert.equal(pendingDetails[1][5],311234);
  assert.deepEqual(pendingComparison.filter(row=>row[1]===pendingSupplier).map(row=>row.slice(4,8)),[[311234,311234,0,'一致']]);assert.deepEqual(pendingComparison.find(row=>row[1]==='合计').slice(4,7),[311234,311234,0]);
  if(process.env.QA_OUT){await pendingSubject.setViewportSize({width:1440,height:1000});await pendingSubject.locator('#preview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});await pendingSubject.locator('#detail-panel').screenshot({path:path.join(process.env.QA_OUT,'quarter-budget-pending-subject-match.png')});}
  const matchedPendingRow=pendingSubject.locator('#preview tr[data-record-id]'),pendingId=await matchedPendingRow.getAttribute('data-record-id');await matchedPendingRow.locator('[data-action=decision]').selectOption('是');await ready(pendingSubject);
  const inheritedPending=pendingSubject.locator('#preview tr[data-manual-record-id]');assert.equal(await inheritedPending.count(),1);assert.equal(await inheritedPending.locator('[data-action=decision]').count(),0,'对应系统记录已明确剔除，手工基准不要求第二次确认');assert.match(await inheritedPending.locator('.confirmed-choice').innerText(),/无需再次确认/);assert.deepEqual((await inheritedPending.locator('td').allTextContents()).slice(9,13),['0.00','311,234.00','-311,234.00','仅手工有']);
  const inheritedDownload=await download(pendingSubject);assert.deepEqual(X.utils.sheet_to_json(inheritedDownload.book.Sheets.下月预算对比,{header:1,defval:''}).filter(row=>row[1]===pendingSupplier).map(row=>row.slice(4,8)),[[0,311234,-311234,'仅手工有']]);
  await legacyCacheClearDecision(pendingSubject,pendingId);await ready(pendingSubject);assert.equal(await inheritedPending.count(),0,'撤销剔除后恢复一致，自动通过');
  await upload(pendingSubject,'manualBudget',pendingManual('26'),'pending-subject-different-date.xlsx');assert(await pendingSubject.locator('#download').isDisabled(),'日期不匹配的两条差异需明确确认');
  const separatePending=await combinedDetails(pendingSubject,[31123400,31123400,0]);assert.equal(separatePending.length,2,'具体付款日不同仍分开列出，不因同月同额而匹配');
  const systemPending=separatePending.find(row=>row[12]==='仅系统有'),manualPending=separatePending.find(row=>row[12]==='仅手工有');assert(systemPending&&manualPending);
  assert.equal(systemPending[8],'2026年12月25日');assert.equal(manualPending[8],'2026年12月26日');assert.deepEqual(systemPending.slice(9,12),['311,234.00','0.00','311,234.00']);assert.deepEqual(manualPending.slice(9,12),['0.00','311,234.00','-311,234.00']);
  assert.equal(await pendingSubject.locator('#record-count').innerText(),'1');assert.equal(await pendingSubject.locator('#preview tr[data-manual-record-id]').count(),1);
  await pendingSubjectContext.close();assert.deepEqual(errors,[]);

  const crossContext=await context(browser),crossA=await opened(crossContext);crossA.on('pageerror',error=>errors.push(error.message));
  const crossSupplier='跨标签三来源同款',crossSummary='2026.10月货款',crossDetails=tab=>detailRecords(tab,crossSupplier);
  await crossA.locator('#budgetStartMonth').fill('2026-12');await crossA.locator('#budgetStartMonth').dispatchEvent('change');await upload(crossA,'negotiated');
  await upload(crossA,'ledger',write(book(people.map(person=>['对账明细-'+person,[ledgerHeaders,...(person==='李奇'?[[crossSupplier,'迈德斯特','',crossSummary,14892,'','否',0,'否','']]:[])]]))),'cross-ledger.xlsx');
  await upload(crossA,'budget',write(book(people.slice(0,4).map(person=>[person,[budgetHeaders,...(person==='邢芳芳'?[[date('2026-12-01'),crossSupplier,'迈德斯特',crossSummary,14892,'未支付','','']]:[])]]))),'cross-budget.xlsx');
  await upload(crossA,'manualBudget',write(book([['Sheet1',[manualHeaders,['正常付款-预估付款','李奇',crossSupplier,'迈德斯特','',crossSummary,14892,date('2026-12-12'),'此款为预估'],['谈判付款-谈判付款表','李奇',unsafeSupplier,'迈德斯特','FP001','货款甲',100,date('2026-12-10'),'']]]])),'cross-manual.xlsx');
  await crossA.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).files).length===4);
  const crossB=await opened(crossContext);crossB.on('pageerror',error=>errors.push(error.message));assert.equal(await crossB.locator('#record-count').innerText(),'5');assert(await crossB.locator('#download').isDisabled());
  const crossRows=await crossDetails(crossA),crossKept=crossRows.find(row=>row.source.includes('cross-ledger.xlsx'));assert(crossKept);assert.equal(crossRows.length,3);const crossChoice='keep:'+crossKept.id;
  await legacyCacheChoose(crossA,crossChoice);assert(await crossA.locator('#download').isDisabled());const crossDate=crossA.locator('[data-action=estimated-payment-date][data-record-id="'+crossKept.id+'"]');await crossDate.fill('2026-12-25');await crossDate.dispatchEvent('change');await ready(crossA);
  await crossB.waitForFunction(id=>document.querySelector('#preview tr[data-record-id="'+id+'"] details.merged-sources'),crossKept.id);await ready(crossB);
  for(const tab of [crossA,crossB]){assert.equal((await crossDetails(tab)).length,1,'同浏览器另一标签页无需重复确认');const row=tab.locator('#preview tr[data-record-id="'+crossKept.id+'"]');assert.deepEqual((await row.locator('td').allTextContents()).slice(9,13),['14,892.00','14,892.00','0.00','一致']);assert.equal(await row.locator('td').nth(8).innerText(),'2026年12月25日');assert.equal(await row.locator('[data-action=decision]').count(),1);assert.equal(await row.locator('[data-action=reason]').count(),1);assert.equal(await row.locator('details.merged-sources [data-source-record-id]').count(),3);}
  await crossB.reload();await crossB.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(crossB);assert.equal(await legacyCacheChoice(crossB),crossChoice);
  const crossRecordA=crossKept,crossRecordB=(await detailRecords(crossB,unsafeSupplier))[0];assert(crossRecordA&&crossRecordB);
  const crossReason=(tab,id)=>tab.locator('#preview tr[data-record-id="'+id+'"] [data-action=reason]');
  await Promise.all([
   (async()=>{await crossReason(crossA,crossRecordA.id).fill('标签A的独立备注');await crossReason(crossA,crossRecordA.id).dispatchEvent('change');})(),
   (async()=>{await crossReason(crossB,crossRecordB.id).fill('标签B的独立备注');await crossReason(crossB,crossRecordB.id).dispatchEvent('change');})()
  ]);
  await crossA.waitForFunction(async({a,b})=>{const d=(await QuarterBudgetCache.load()).settings.decisions;return d[a]?.reason.includes('标签A的独立备注')&&d[b]?.reason==='标签B的独立备注';},{a:crossRecordA.id,b:crossRecordB.id});
  await crossA.waitForFunction(id=>document.querySelector('#preview tr[data-record-id="'+id+'"] [data-action=reason]')?.value==='标签B的独立备注',crossRecordB.id);
  await crossB.waitForFunction(id=>document.querySelector('#preview tr[data-record-id="'+id+'"] [data-action=reason]')?.value.includes('标签A的独立备注'),crossRecordA.id);
  await crossReason(crossA,crossRecordA.id).fill('标签A尚未提交的说明草稿');await crossReason(crossB,crossRecordB.id).fill('标签B第二次更新');await crossReason(crossB,crossRecordB.id).dispatchEvent('change');
  await crossA.waitForFunction(async id=>(await QuarterBudgetCache.load()).settings.decisions[id]?.reason==='标签B第二次更新',crossRecordB.id);
  await crossA.waitForTimeout(150);assert.equal(await crossReason(crossA,crossRecordA.id).inputValue(),'标签A尚未提交的说明草稿','收到另一页更新不能覆盖聚焦中的未提交说明');
  await crossReason(crossA,crossRecordA.id).dispatchEvent('change');
  await crossB.waitForFunction(async({a,b})=>{const d=(await QuarterBudgetCache.load()).settings.decisions;return d[a]?.reason.includes('标签A尚未提交的说明草稿')&&d[b]?.reason==='标签B第二次更新';},{a:crossRecordA.id,b:crossRecordB.id});
  await crossA.waitForFunction(id=>document.querySelector('#preview tr[data-record-id="'+id+'"] [data-action=reason]')?.value==='标签B第二次更新',crossRecordB.id);
  await crossB.waitForFunction(id=>document.querySelector('#preview tr[data-record-id="'+id+'"] [data-action=reason]')?.value.includes('标签A尚未提交的说明草稿'),crossRecordA.id);
  assert.equal(await legacyCacheChoice(crossA),crossChoice);assert.equal(await legacyCacheChoice(crossB),crossChoice,'其它记录的并发更新不能丢失合并确认');
  await crossA.evaluate(()=>{
   const original=QuarterBudgetCache.updateChoices;window.__qaOriginalChoices=original;let calls=0;
   const laterCalls=new Promise(resolve=>{window.__qaReleaseLaterChoices=resolve;});
   QuarterBudgetCache.updateChoices=async(...args)=>{
    if(++calls===1){const saved=await original(...args);window.__qaFirstChoiceCommitted=true;await new Promise(resolve=>{window.__qaReleaseFirstChoice=resolve;});return saved;}
    // Delay later transactions too, so stale eagerly captured patches cannot win by timing.
    await laterCalls;return original(...args);
   };
  });
  await crossReason(crossA,crossRecordA.id).fill('重放测试：A第一笔');await crossReason(crossA,crossRecordA.id).dispatchEvent('change');
  await crossA.waitForFunction(()=>window.__qaFirstChoiceCommitted&&window.__qaReleaseFirstChoice);
  await crossReason(crossA,crossRecordB.id).fill('重放测试：A第二笔');await crossReason(crossA,crossRecordB.id).dispatchEvent('change');
  await crossReason(crossB,crossRecordA.id).fill('重放测试：B较新第一笔');await crossReason(crossB,crossRecordA.id).dispatchEvent('change');
  await crossB.waitForFunction(async id=>(await QuarterBudgetCache.load()).settings.decisions[id]?.reason.includes('重放测试：B较新第一笔'),crossRecordA.id);
  await crossA.evaluate(()=>{window.__qaReleaseFirstChoice();window.__qaReleaseLaterChoices();});
  await crossA.waitForFunction(async({a,b})=>{const d=(await QuarterBudgetCache.load()).settings.decisions;return d[a]?.reason.includes('重放测试：B较新第一笔')&&d[b]?.reason==='重放测试：A第二笔';},{a:crossRecordA.id,b:crossRecordB.id});
  for(const tab of [crossA,crossB]){
   await tab.waitForFunction(({a,b})=>document.querySelector('#preview tr[data-record-id="'+a+'"] [data-action=reason]')?.value.includes('重放测试：B较新第一笔')&&document.querySelector('#preview tr[data-record-id="'+b+'"] [data-action=reason]')?.value==='重放测试：A第二笔',{a:crossRecordA.id,b:crossRecordB.id});
   assert.equal(await legacyCacheChoice(tab),crossChoice,'保存队列放行后仍保留当前合并确认');
  }
  await crossA.evaluate(()=>{QuarterBudgetCache.updateChoices=window.__qaOriginalChoices;delete window.__qaOriginalChoices;delete window.__qaFirstChoiceCommitted;delete window.__qaReleaseFirstChoice;delete window.__qaReleaseLaterChoices;});
  await crossReason(crossA,crossRecordB.id).fill('直接下载前的最新备注');
  const blurDownload=await download(crossA),blurDetails=X.utils.sheet_to_json(blurDownload.book.Sheets.付款汇总明细,{header:1,defval:''});
  assert(blurDetails.some(row=>row[1]===unsafeSupplier&&String(row[8]).includes('直接下载前的最新备注')),'说明失焦触发保存时，首次点击下载应等待保存并包含最新说明');
  assert.deepEqual((await crossA.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions))[crossRecordB.id],{excluded:'',reason:'直接下载前的最新备注'},'说明保留不隐式改变确认状态');
  await upload(crossA,'manualBudget',write(book([['Sheet1',[manualHeaders]]])),'cross-tab-replacement.xlsx');assert(await crossA.locator('#download').isDisabled());assert.equal(await legacyCacheChoice(crossA),'');assert.equal(await crossA.locator('#record-count').innerText(),'4');
  await crossA.waitForFunction(async()=>{const c=await QuarterBudgetCache.load();return c.files.manualBudget.filename==='cross-tab-replacement.xlsx'&&Object.keys(c.settings.decisions).length===0;});
  const newManualFingerprint=await crossA.evaluate(async()=>(await QuarterBudgetCache.load()).files.manualBudget.fingerprint);
  await crossReason(crossB,crossRecordB.id).fill('旧文件标签页的过期说明');await crossReason(crossB,crossRecordB.id).dispatchEvent('change');await crossA.waitForTimeout(150);
  const replacementCache=await crossA.evaluate(async()=>QuarterBudgetCache.load());assert.equal(replacementCache.files.manualBudget.fingerprint,newManualFingerprint);assert.equal(replacementCache.settings.fingerprints.manualBudget,newManualFingerprint);assert.deepEqual(replacementCache.settings.decisions,{},'旧来源标签页不能将旧确认写回新文件');assert.equal(await legacyCacheChoice(crossA),'');assert.equal(await crossA.locator('#record-count').innerText(),'4');
  await crossContext.close();assert.deepEqual(errors,[]);

  const migration=await context(browser),old=await opened(migration);
  await old.evaluate(async payload=>{
   const entries=[];for(const [role,bytes]of Object.entries(payload)){const buffer=new Uint8Array(bytes).buffer,digest=await crypto.subtle.digest('SHA-256',buffer);entries.push({kind:'file',role,value:{filename:role+'.xlsx',bytes:buffer,fingerprint:[...new Uint8Array(digest)].map(v=>v.toString(16).padStart(2,'0')).join(''),importedAt:'2026-11-01T00:00:00Z'}});}
   await new Promise((resolve,reject)=>{const request=indexedDB.open('gylsjqx-quarter-budget-files',1);request.onerror=()=>reject(request.error);request.onsuccess=()=>{const db=request.result,tx=db.transaction('files','readwrite'),s=tx.objectStore('files');s.clear();for(const e of entries)s.put(e,e.role);s.put({kind:'settings',value:{mode:'existing',decisions:{stale:{excluded:'是',reason:'旧选择'}},matches:{stale:'old'}}},'@settings');tx.oncomplete=()=>{db.close();resolve();};tx.onerror=()=>reject(tx.error);};});
  },Object.fromEntries(['negotiated','ledger','budget','existing','evidence'].map(role=>[role,[...(files[role]||files.manualBudget)]])));
  await old.reload();await old.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(old);
  const cache=await old.evaluate(async()=>QuarterBudgetCache.load());assert.deepEqual(Object.keys(cache.files).sort(),['budget','ledger','negotiated']);assert.equal(cache.settings.schema,2);assert.deepEqual(cache.settings.decisions,{});assert.deepEqual(cache.settings.matches,{});
  assert(await old.locator('#comparison-panel').isHidden());assert.equal(await old.locator('#record-count').innerText(),'5');
  const keys=await old.evaluate(()=>new Promise((resolve,reject)=>{const r=indexedDB.open('gylsjqx-quarter-budget-files',1);r.onsuccess=()=>{const db=r.result,tx=db.transaction('files'),q=tx.objectStore('files').getAllKeys();q.onsuccess=()=>resolve(q.result);tx.oncomplete=()=>db.close();};r.onerror=()=>reject(r.error);}));
  assert(!keys.includes('existing')&&!keys.includes('evidence'));
  await old.evaluate(async()=>{const cached=await QuarterBudgetCache.load(),id=document.querySelector('#preview tbody tr[data-record-id]').dataset.recordId;await QuarterBudgetCache.saveState({...cached.settings,budgetStartMonth:'2000-01',monthEdited:false,decisions:{[id]:{excluded:'是',reason:'旧月份选择'}}});});
  await old.reload();await old.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(old);
  assert.notEqual(await old.locator('#budgetStartMonth').inputValue(),'2000-01');assert.deepEqual(await old.evaluate(async()=>(await QuarterBudgetCache.load()).settings.decisions),{},'自动起月变化后不恢复旧月份的决定');await migration.close();

  const blocked=await context(browser,true),fallback=await opened(blocked);await sources(fallback);await ready(fallback);assert.match(await fallback.locator('#cache-status').innerText(),/缓存未能更新/);await blocked.close();
  const homeContext=await context(browser),home=await homeContext.newPage(),homeErrors=[];home.on('pageerror',error=>homeErrors.push(error.message));
  await home.goto(new URL('index.html',configured).href,{waitUntil:'networkidle'});await home.evaluate(()=>PaymentCache.put('quarter-qa-sentinel',{preserve:true}));
  await home.locator('[data-tool="quarter-budget"].tool-tab').click();let frame=await(await home.locator('iframe[data-tool="quarter-budget"]').elementHandle()).contentFrame();await frame.waitForFunction(()=>window.QuarterBudgetToolReady);
  await sources(frame);await ready(frame);assert.equal(await home.locator('#toolTitle').innerText(),'季度预算整理');
  await frame.waitForFunction(async()=>Object.keys((await QuarterBudgetCache.load()).files).length===3);
  await home.locator('[data-tool="funds-ledger"].tool-tab').click();await home.locator('[data-tool="quarter-budget"].tool-tab').click();assert.equal(await frame.locator('#record-count').innerText(),'5');
  await home.reload();await home.locator('iframe[data-tool="quarter-budget"]').waitFor();frame=await(await home.locator('iframe[data-tool="quarter-budget"]').elementHandle()).contentFrame();await frame.waitForFunction(()=>window.QuarterBudgetToolReady);await ready(frame);assert.equal(await frame.locator('#record-count').innerText(),'5');
  const homeDownload=home.waitForEvent('download');await frame.locator('#download').click();assert.match((await homeDownload).suggestedFilename(),/_V1\.xlsx$/);
  await frame.locator('#clear-cache').click();await frame.locator('#cache-status').filter({hasText:'已清空'}).waitFor();assert.deepEqual(await home.evaluate(()=>PaymentCache.get('quarter-qa-sentinel')),{preserve:true});assert.deepEqual(homeErrors,[]);await homeContext.close();
  console.log(JSON.stringify({status:'PASS',base:appURL,fourSlots:true,manualForecast:true,manualComparison:true,manualOnlyDecision:true,paymentTime:true,pendingSubjectMatch:true,keepUndatedLedger:true,headerFilters:true,monthlyDownload:true,subjectSplitDownload:true,crossTabChoices:true,uncomparedAmounts:true,remarkLedgerMatch:true,combinedDetails:true,perPaymentComparison:true,notesColumn:true,mergedSources:true,resultFilter:true,globalIssueGate:true,evidenceChoice:true,comparisonFilters:true,fixedSeventeenColumns:true,inlineReview:true,reviewMobile:true,duplicateGroups:true,inferredDuplicateMonth:true,duplicateGate:true,missingAmountGate:true,crossYear:true,manualMonthPriority:true,cacheMigration:true,cacheRestore:true,replacement:true,lateRead:true,export:true,version:true,mobile:true,home:true,storageFallback:true,errors}));
 } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
