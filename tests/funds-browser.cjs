const assert=require('node:assert/strict'),fs=require('node:fs/promises'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixtures,NORMAL_HEADERS,REVIEW_HEADERS,NEGOTIATED_HEADERS}=require('./funds-fixtures.cjs');
const REAL_PATHS={ledger:'采购付款台账.xlsx',applications:'付款申请汇总_1024.xlsx',negotiated:'采购付款台账_1020.xlsx',oa:'MDST-对公付款-20261024190903.xlsx'};
const FILE_IDS={ledger:'ledgerFile',applications:'applicationsFile',negotiated:'negotiatedFile',oa:'oaFile'};
const fields=sheet=>Object.fromEntries(Array.from({length:X.utils.decode_range(sheet['!ref']).e.c+1},(_,i)=>[sheet[X.utils.encode_cell({r:0,c:i})]?.v??'',i]));
const renamedHeader=name=>typeof name==='number'||/^\d{5}$/.test(String(name))?X.SSF.format('yyyy"年"m"月"d"日"',Number(name)):({'供应商':'供应商全称','供应商名称':'供应商全称','对公付款0A流程号':'合同编号','对公付款OA流程号':'合同编号','付款OA号':'合同编号','申请付款金额':'本次申请付款金额','摘要':'付款事由','应付款时间':'应付时间','跟单员':'对接人'}[name]||name);
const normalCell=(sheet,header,r=1)=>sheet[X.utils.encode_cell({r,c:NORMAL_HEADERS.indexOf(header)})];
const negAddress=(sheet,address,headers=NEGOTIATED_HEADERS)=>{const at=X.utils.decode_cell(address),c=fields(sheet)[renamedHeader(headers[at.c])];assert(Number.isInteger(c),'原列缺失 '+headers[at.c]);return X.utils.encode_cell({r:at.r,c});};
const negCell=(sheet,address)=>sheet[negAddress(sheet,address)];
function compareNegotiated(before,after){
 assert.equal(X.utils.decode_range(after['!ref']).e.r,X.utils.decode_range(before['!ref']).e.r,'谈判表原行范围必须完整保留');
 const headers=fields(before),sourceHeaders=Array.from({length:X.utils.decode_range(before['!ref']).e.c+1},(_,c)=>before[X.utils.encode_cell({r:0,c})]?.v??''),map=address=>negAddress(after,address,sourceHeaders),allowed=new Set(['对公付款0A流程号','对公付款OA流程号','付款OA号','应付款时间','应付时间','是否提交付款申请单','当前节点','未操作者','流程状态','申请人','流程编号'].map(h=>headers[h]).filter(Number.isInteger));
 const supplementOnly=new Set(['对公付款0A流程号','对公付款OA流程号','付款OA号','付款主体','单据号【财务应付单】'].map(h=>headers[h]).filter(Number.isInteger));
 const movedFormula=formula=>formula.replace(/(\$?)([A-Z]{1,3})(\$?)([0-9]+)/g,(_,abs,col,rowAbs,row)=>{const moved=X.utils.decode_cell(map(col+row));return abs+X.utils.encode_col(moved.c)+rowAbs+row;});
 for(const address of Object.keys(before).filter(k=>/^[A-Z]+[0-9]+$/.test(k))){
  const at=X.utils.decode_cell(address),col=at.c;if(allowed.has(col))continue;
  const a=before[address],b=after[map(address)];assert.ok(b,'原单元格丢失 '+address);
  const mayFill=supplementOnly.has(col)&&!a.f&&a.t!=='e'&&!String(a.v??'').trim();
  if(a.f){assert.equal(b.f,movedFormula(a.f),'原公式引用未同步移动 '+address);assert.equal(b.v,a.v,'原公式计算结果改变 '+address);}else if(!mayFill)assert.deepEqual(b.v,at.r===0?renamedHeader(a.v):a.v,'原内容改变 '+address);
  assert.equal(b.z,at.r===0&&a.t==='n'&&X.SSF.is_date(a.z)?'@':a.z,'原数字格式改变 '+address);
  if(a.c)assert.deepEqual(b.c,a.c,'原批注改变 '+address);
 }
 assert.deepEqual(after['!merges'],before['!merges']?.map(m=>({s:X.utils.decode_cell(map(X.utils.encode_cell(m.s))),e:X.utils.decode_cell(map(X.utils.encode_cell(m.e)))})),'原合并关系随列迁移');
}
(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8940/',real=process.env.REAL_FUNDS==='1',out=process.env.QA_OUTPUT||'/private/tmp/funds-qa';
 if(real)assert.equal(new URL(base).hostname,'127.0.0.1','真实台账只在本地验证');
 await fs.mkdir(out,{recursive:true});
 const data=real?Object.fromEntries(await Promise.all(Object.entries(REAL_PATHS).map(async([k,n])=>[k,await fs.readFile(path.join('/Users/qingtianzhu/Desktop/资金台账',n))]))):await fixtures();
 const selectedName=real?'采购付款台账_汇总1017（谈判付款）':data.sheetName;
 const input={};for(const key of ['ledger','applications','negotiated','oa'])input[key]={name:real?REAL_PATHS[key]:key+'.xlsx',book:X.read(data[key],{cellNF:true,cellStyles:true})};input.negotiated.sheetName=selectedName;const coreResult=C.build(input);
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage({viewport:{width:1440,height:1000}}),errors=[];let downloads=0;page.on('pageerror',e=>errors.push(e.message));page.on('download',()=>downloads++);
  await page.route('**/*',r=>new URL(r.request().url()).origin===new URL(base).origin?r.continue():r.abort());
  await page.route(url=>url.pathname.endsWith('/funds.html')&&!url.searchParams.has('v'),r=>r.fulfill({contentType:'text/html',body:'<p id="stale-funds-page">旧缓存页面，无法上传</p>'}));
  await page.clock.setFixedTime(new Date('2026-10-24T00:30:00Z'));
  await page.goto(base,{waitUntil:'networkidle'});const homepage=page.url();
  await page.locator('.tool-tab[data-tool="funds"]').click();assert.equal(page.url(),homepage);
  let frame=page.frameLocator('iframe[data-tool="funds"]');
  await frame.locator('#ledgerFile').waitFor();assert.match(await page.locator('iframe[data-tool="funds"]').getAttribute('src'),/[?&]v=/);
  async function confirmSummaryHeader(target=frame){
   if(real)return;
   await target.locator('#negotiatedPreview').waitFor();
   const choice=target.locator('[data-issue-id^="summary-classification-header:"] [data-decision]');
   if(await choice.count()&&await choice.inputValue()!=='keep')await choice.selectOption('keep');
  }
  async function upload(key,bytes=data[key]){await frame.locator('#'+FILE_IDS[key]+':not([disabled])').waitFor();await frame.locator('#'+FILE_IDS[key]).setInputFiles({name:real?REAL_PATHS[key]:key+'.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:bytes});}
  if(!real){await upload('negotiated',data.noMatch);await frame.locator('#negotiatedInfo').filter({hasText:/谈判付款/}).waitFor();assert(await frame.locator('#analyze').isDisabled());await upload('negotiated',data.single);await frame.locator('#negotiatedSheet option').filter({hasText:'其他月份谈判付款'}).waitFor({state:'attached'});assert.equal(await frame.locator('#negotiatedSheet').inputValue(),'其他月份谈判付款');}
  for(const key of ['ledger','applications','oa','negotiated'])await upload(key);
  await frame.locator('#negotiatedSheet option').filter({hasText:selectedName}).first().waitFor({state:'attached'});
  assert.equal(await frame.locator('#negotiatedSheet').inputValue(),'','多候选必须等待用户选择');
  assert(await frame.locator('#analyze').isDisabled());
  await frame.locator('#negotiatedSheet').selectOption({label:selectedName});
  if(!real){
   const versionsBefore=await page.evaluate(()=>localStorage.getItem('funds-export-versions'));
   await frame.locator('body').evaluate(()=>{window.__fundsExportForQA=window.FundsExport;window.FundsExport=async()=>{throw Error('模拟导出生成失败');};});
   await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();
   await frame.locator('#status').filter({hasText:'模拟导出生成失败'}).waitFor().catch(async error=>{throw new Error(error.message+'；实际状态：'+await frame.locator('#status').innerText()+'；核对：'+await frame.locator('#pendingCount').innerText());});
   assert(await frame.locator('#download').isDisabled(),'生成失败时禁止下载');assert.equal(downloads,0,'生成失败不能触发下载');
   assert.equal(await page.evaluate(()=>localStorage.getItem('funds-export-versions')),versionsBefore,'生成失败不能递增版本');
   await frame.locator('body').evaluate(()=>{window.FundsExport=window.__fundsExportForQA;delete window.__fundsExportForQA;});
  }
  await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();
  await frame.locator('#normalPreview').waitFor();
  assert.equal(await frame.locator('.issue[data-issue-id^="classification:"]').count(),0,'空名称或空金额应直接纳入正常付款，无需分类核对');
  assert.equal(await frame.locator('.issue[data-issue-id^="payment-match:"],.issue[data-issue-id^="identity:"]').count(),0,'谈判表付款信息不依赖台账匹配；名称或主体空白不阻挡整理');
  assert.equal(await frame.locator('.issue[data-issue-id^="application:"]').count(),0,'申请状态自动按供应商和金额填写，不要求人工确认');
  assert.equal(await frame.locator('.issue[data-issue-id^="date:"]').count(),0,'无法识别的登记月份或应付款时间保留原值，不要求人工确认');
  const pending=()=>frame.locator('#pendingCount').innerText().then(s=>Number(s.match(/\d+/)?.[0]||0));
  const initialPending=await pending();
  assert.equal(initialPending,0,'不同OA号不列冲突核对，无匹配申请自动标记未提交');
  if(initialPending)assert(await frame.locator('#download').isDisabled(),'待核对时禁止下载');
  async function resolveKeep(){
   for(let count=0;count<800&&await pending();count++){
    const unresolved=frame.locator('[data-decision]');let applied=false;
    for(let i=0;i<await unresolved.count();i++){
     const select=unresolved.nth(i),selected=await select.evaluate(e=>[...e.selectedOptions].map(o=>o.value).filter(Boolean));if(selected.length)continue;
     const values=await select.locator('option').evaluateAll(opts=>opts.map(o=>o.value));assert(values.includes('keep'),'缺少明确保留原值操作');
     await select.selectOption(['keep']);applied=true;break;
    }
    if(!applied)throw Error('待核对事项无法通过明确保留原值解决');
   }
   assert.equal(await pending(),0,'未完成所有核对');
   await frame.locator('#download:not([disabled])').waitFor();
  }
  await resolveKeep();
  const classificationText=await frame.locator('#classificationSummary').innerText();
  assert.match(classificationText,new RegExp(`${coreResult.stats.negotiatedLedgerRows} 条[^；。\\n]*谈判付款`));
  assert.match(classificationText,new RegExp(`${real?coreResult.stats.normalRows:5} 条[^；。\\n]*纳入正常付款`));
  assert.doesNotMatch(classificationText,/无对公付款 OA 号未纳入正常付款/);
  assert.match(classificationText,/0 条分类缺失或异常待核对/);
  const previewText=await frame.locator('#normalPreview').innerText();
  assert.deepEqual((await frame.locator('#normalPreview th').allTextContents()).slice(NORMAL_HEADERS.indexOf('是否提交付款申请单'),NORMAL_HEADERS.indexOf('是否提交付款申请单')+4),['是否提交付款申请单','申请日期','提交时间汇总','当前节点']);
  const previewSubmissions=await frame.locator('#normalPreview tbody tr td:nth-child('+(NORMAL_HEADERS.indexOf('提交时间汇总')+1)+')').allTextContents();
  const previewDates=await frame.locator('#normalPreview tbody tr td:nth-child('+(NORMAL_HEADERS.indexOf('申请日期')+1)+')').allTextContents();
  for(const id of ['normalPreview','negotiatedPreview'])assert(await frame.locator('#'+id+' .flow-code').evaluateAll((cells,id)=>cells.length>0&&cells.every(c=>getComputedStyle(c).whiteSpace===(id==='negotiatedPreview'&&c.tagName==='TD'?'pre':'nowrap')&&getComputedStyle(c).maxWidth==='none'&&(id==='negotiatedPreview'||!/[\r\n]/.test(c.textContent))),id),'流程编号自适应，谈判原文保留手动换行');
  assert.equal(await frame.locator('#normalPreview th').nth(NORMAL_HEADERS.indexOf('是否对账')).textContent(),'是否对账');
  assert.equal(await frame.locator('#normalPreview th').nth(NORMAL_HEADERS.indexOf('申请付款的日期')).innerText(),'申请付款的日期');assert.equal(await frame.locator('#normalPreview th').nth(0).innerText(),'对接人');
  const previewWeeks=await frame.locator('#normalPreview tbody tr td:nth-child('+(NORMAL_HEADERS.indexOf('申请付款的日期')+1)+')').allTextContents();
  const previewReconciled=await frame.locator('#normalPreview tbody tr td:nth-child('+(NORMAL_HEADERS.indexOf('是否对账')+1)+')').allTextContents();
  assert.equal(previewReconciled.filter(v=>v==='已对账').length,real?coreResult.stats.normalRows:5);
  assert.equal(previewReconciled.filter(v=>v==='未对账').length,0);
  await page.locator('.tool-tab[data-tool="payment"]').click();await page.locator('.tool-tab[data-tool="funds"]').click();
  assert.equal(await page.locator('#toastArea .toast').count(),0,'旧工具提示不应显示在资金整理页面');
  assert.equal(await frame.locator('#normalPreview').innerText(),previewText);assert.equal(await pending(),0);
  await page.screenshot({path:out+'/page.png',fullPage:true});
  async function download(version){const event=page.waitForEvent('download');await frame.locator('#download').click();const d=await event;assert.equal(d.suggestedFilename(),`付款节奏跟进-2026-10-24-V${version}.xlsx`);const target=out+'/V'+version+'.xlsx';await d.saveAs(target);return fs.readFile(target);}
  const bytes=await download(1);const saved=X.read(bytes,{type:'buffer',cellNF:true,cellStyles:true}),original=X.read(data.negotiated,{type:'buffer',cellNF:true,cellStyles:true});
  assert.deepEqual(saved.SheetNames,C.outputSheetPlan(original.SheetNames,selectedName).map(item=>item.name));compareNegotiated(original.Sheets[selectedName],saved.Sheets.谈判付款);if(!real){assert.equal(negCell(saved.Sheets.谈判付款,'L2').v,original.Sheets[selectedName].L2.v);assert.equal(negCell(saved.Sheets.谈判付款,'L2').z,original.Sheets[selectedName].L2.z,'缺原OA号的日期及格式保留');assert.equal(negCell(saved.Sheets.谈判付款,'L3').v,46329);assert.equal(X.SSF.format(negCell(saved.Sheets.谈判付款,'L3').z,46329),'2026年11月3日');}
  if(!real)for(const name of ['辅助说明','谈判付款-反馈'])assert.deepEqual(saved.Sheets[name],original.Sheets[name],name+'原内容和格式应保持');
  const negotiatedHeaders=fields(saved.Sheets.谈判付款),previewColumnNames=await frame.locator('#negotiatedPreview th').allTextContents();assert.deepEqual(previewColumnNames.slice(0,8),C.PAYMENT_HEADERS);for(const [name,col]of Object.entries(fields(original.Sheets[selectedName])))if(name)assert.equal(negotiatedHeaders[renamedHeader(name)],coreResult.negotiated.columnOrder.indexOf(col),'原列映射：'+name);for(const key of ['提交付款申请单日期','提交时间汇总','付款自然周','是否提交付款申请单','流程编号'])assert.equal(previewColumnNames.indexOf(key),negotiatedHeaders[key]??-1);
  for(const key of ['提交付款申请单日期','提交时间汇总','付款自然周'])assert.equal(negotiatedHeaders[key],fields(original.Sheets[selectedName])[key]===undefined?undefined:coreResult.negotiated.columnOrder.indexOf(fields(original.Sheets[selectedName])[key]),'不新增停用字段：'+key);
  const managed=new Set(coreResult.negotiated.managedColumns),keepsRows=Array.from({length:X.utils.decode_range(original.Sheets[selectedName]['!ref']).e.c+1},(_,i)=>i).some(c=>!managed.has(c));
  for(const sheet of C.OUTPUT_SHEETS.map(name=>saved.Sheets[name])){
   const negotiated=sheet===saved.Sheets.谈判付款;assert.equal(sheet['!autofilter'].ref,sheet['!ref'],'四张结果表首行筛选覆盖全部列');
   if(negotiated&&keepsRows)assert.deepEqual(sheet['!rows'],original.Sheets[selectedName]['!rows'],'含手工列时保留原行高和隐藏状态');
   else for(const row of sheet['!rows']||[])if(row){assert([saved.Sheets.付款申请核对,saved.Sheets.谈判付款付款表付款节奏].includes(sheet)?row.hpt>=30:row.hpt===30);assert(!row.hidden);}
   assert((sheet['!cols']||[]).slice(0,X.utils.decode_range(sheet['!ref']).e.c+1).every((c,i)=>negotiated&&!managed.has(coreResult.negotiated.columnOrder[i])||c.width>=12&&c.width<=(sheet===saved.Sheets.付款申请核对?255:X.utils.sheet_to_json(sheet,{header:1})[0][i]&&['流程编号','付款自然周','申请付款的日期','合同编号','开票时间','OA合同编号'].includes(X.utils.sheet_to_json(sheet,{header:1})[0][i])?255:80)),'业务列宽自适应且有合理范围');
  }
  for(const [col,min] of [[NORMAL_HEADERS.indexOf('合同编号'),32],[NORMAL_HEADERS.indexOf('开票时间'),22],[NORMAL_HEADERS.indexOf('OA合同编号'),32]])assert(saved.Sheets.正常付款['!cols'][col].width>=min,'正常付款 OA 号、开票时间和合同编号必须充分加宽');
  const normal=X.utils.sheet_to_json(saved.Sheets.正常付款,{header:1,defval:''});assert.deepEqual(normal[0],NORMAL_HEADERS);assert.deepEqual(normal.slice(1).map(row=>row[1]),coreResult.normalRows.map(row=>row[1].v));
  assert.deepEqual(normal.slice(1).map((_,i)=>X.utils.format_cell(saved.Sheets.正常付款[X.utils.encode_cell({r:i+1,c:NORMAL_HEADERS.indexOf('申请日期')})])),previewDates,'申请日期的预览与导出一致');
  assert.deepEqual(normal.slice(1).map(row=>row[NORMAL_HEADERS.indexOf('提交时间汇总')]),previewSubmissions,'提交时间汇总的预览与导出一致');
  const exportedWeeks=normal.slice(1).map((_,i)=>X.utils.format_cell(saved.Sheets.正常付款[X.utils.encode_cell({r:i+1,c:NORMAL_HEADERS.indexOf('申请付款的日期')})]));
  assert.deepEqual(exportedWeeks,previewWeeks,'申请付款的日期预览与导出一致');
  if(!real)for(const week of exportedWeeks)assert.equal(week,'2026/10/26周');
  const applicationReview=X.utils.sheet_to_json(saved.Sheets.付款申请核对,{header:1,defval:''});assert.deepEqual(applicationReview[0],REVIEW_HEADERS);
  assert.equal(applicationReview.length-1,coreResult.reviewRows.length,'核对导出与核心结果一致');
  assert.deepEqual(applicationReview.slice(1).reduce((counts,row)=>(counts[row[4]]=(counts[row[4]]||0)+1,counts),{}),coreResult.reviewRows.reduce((counts,row)=>(counts[row[4].v]=(counts[row[4].v]||0)+1,counts),{}));
  assert.equal(saved.Sheets.付款申请核对['!autofilter'].ref,`A1:J${applicationReview.length}`);
  assert(applicationReview.slice(1).every(row=>row[5]&&row[6]&&row[7]&&Number.isInteger(row[8])),'付款申请核对须包含说明和来源文件、工作表、行号');
  assert.equal(normal.length-1,real?coreResult.stats.normalRows:5);assert.equal(saved.Sheets.正常付款['!autofilter'].ref,`A1:${X.utils.encode_col(NORMAL_HEADERS.length-1)}${normal.length}`);
  assert(normal.slice(1).every(row=>row[NORMAL_HEADERS.indexOf('是否谈判付款')]==='否'),'正常付款只来自台账否或空白分类');
  assert.deepEqual(normal.slice(1).map(row=>row[NORMAL_HEADERS.indexOf('是否对账')]),previewReconciled,'导出对账状态必须与预览一致');
  assert(normal.slice(1).every(row=>String(row[NORMAL_HEADERS.indexOf('合同编号')]??'').trim()),'每笔正常付款显示原 OA 或未提交OA');
  const metadata=await frame.locator('body').evaluate(async(_,{bytes,source,managedColumns})=>{
   const zip=await JSZip.loadAsync(new Uint8Array(bytes)),src=await JSZip.loadAsync(new Uint8Array(source)),parse=x=>new DOMParser().parseFromString(x,'application/xml'),all=(doc,n)=>[...doc.getElementsByTagNameNS('*',n)];
   const book=parse(await zip.file('xl/workbook.xml').async('string')),rels=parse(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
   const normal=all(book,'sheet').find(e=>e.getAttribute('name')==='正常付款');const relation=all(rels,'Relationship').find(e=>e.getAttribute('Id')===normal.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id'));
   const target=relation.getAttribute('Target');const file=target.startsWith('/')?target.slice(1):'xl/'+target;
   const sheet=parse(await zip.file(file).async('string'));const style=await zip.file('xl/styles.xml').async('string'),old=await src.file('xl/styles.xml').async('string');
   const styles=parse(style),oldStyles=parse(old);const prefix={};for(const tag of ['fonts','fills','borders','cellXfs']){const a=all(oldStyles,tag)[0],b=all(styles,tag)[0];prefix[tag]=a?[...a.children].every((el,i)=>el.isEqualNode(b.children[i])):true;}
   const xfs=all(styles,'cellXfs')[0],borders=all(styles,'borders')[0],fills=all(styles,'fills')[0],shared=zip.file('xl/sharedStrings.xml')?all(parse(await zip.file('xl/sharedStrings.xml').async('string')),'si').map(si=>all(si,'t').map(t=>t.textContent).join('')):[],layoutErrors=[];
   const text=c=>c.getAttribute('t')==='s'?shared[Number(all(c,'v')[0]?.textContent)]||'':c.getAttribute('t')==='inlineStr'?all(c,'t').map(t=>t.textContent).join(''):all(c,'v')[0]?.textContent??'';
   for(const entry of all(book,'sheet').filter(entry=>FundsCore.OUTPUT_SHEETS.includes(entry.getAttribute('name')))){
    const relation=all(rels,'Relationship').find(e=>e.getAttribute('Id')===entry.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')),doc=parse(await zip.file(new URL(relation.getAttribute('Target'),'https://xlsx.invalid/xl/workbook.xml').pathname.slice(1)).async('string')),cells=all(doc,'c').filter(c=>entry.getAttribute('name')!=='谈判付款'||managedColumns.includes(XLSX.utils.decode_cell(c.getAttribute('r')).c)),flowColumns=new Set(cells.filter(c=>/^[A-Z]+1$/.test(c.getAttribute('r'))&&['流程编号','付款自然周','申请付款的日期',...(entry.getAttribute('name')==='正常付款'?['合同编号','开票时间','OA合同编号']:[])].includes(text(c))).map(c=>c.getAttribute('r').replace(/\d+/,'')));
    for(const c of cells){const ref=c.getAttribute('r'),xf=xfs.children[Number(c.getAttribute('s')||0)],border=borders.children[Number(xf.getAttribute('borderId')||0)],fill=fills.children[Number(xf.getAttribute('fillId')||0)],header=/^[A-Z]+1$/.test(ref);
     if((text(c)!==''||all(c,'f').length)&&['left','right','top','bottom'].some(edge=>!all(border,edge)[0]?.getAttribute('style')||all(border,edge)[0]?.getAttribute('style')==='none'))layoutErrors.push(entry.getAttribute('name')+'!'+ref+' 缺少边框');
     if((text(c)!==''||all(c,'f').length)&&['left','right','top','bottom'].some(edge=>all(all(border,edge)[0],'color')[0]?.getAttribute('rgb')!=='FF404040'))layoutErrors.push(entry.getAttribute('name')+'!'+ref+' 边框不是既有深灰色');
     if(header&&all(fill,'fgColor')[0]?.getAttribute('rgb')!=='FF315B9D')layoutErrors.push(entry.getAttribute('name')+'!'+ref+' 表头底色不同');
     if(flowColumns.has(ref.replace(/\d+/,''))&&(all(xf,'alignment')[0]?.getAttribute('wrapText')!=='0'||/[\r\n]/.test(text(c))))layoutErrors.push(entry.getAttribute('name')+'!'+ref+' 流程编号换行');
    }
    const populatedColumns=new Set(cells.filter(c=>text(c)!==''||all(c,'f').length).map(c=>c.getAttribute('r').replace(/\d+/,''))),byRef=new Map(cells.map(c=>[c.getAttribute('r'),c])),lastRow=XLSX.utils.decode_range(all(doc,'dimension')[0].getAttribute('ref')).e.r+1;
    for(const col of populatedColumns)for(let r=1;r<=lastRow;r++){const cell=byRef.get(col+r),xf=cell&&xfs.children[Number(cell.getAttribute('s')||0)],border=xf&&borders.children[Number(xf.getAttribute('borderId')||0)];if(!border||['left','right','top','bottom'].some(edge=>!all(border,edge)[0]?.getAttribute('style')||all(border,edge)[0]?.getAttribute('style')==='none'))layoutErrors.push(entry.getAttribute('name')+'!'+col+r+' 空白格边框不连续');}
   }
   return {frozen:all(sheet,'pane')[0]?.getAttribute('ySplit'),stylesPreserved:prefix,bodyColor:style.includes('FFFFFFFF'),layoutErrors};
  },{bytes:[...bytes],source:[...data.negotiated],managedColumns:coreResult.negotiated.managedColumns.map(c=>coreResult.negotiated.columnOrder.indexOf(c))});
  assert.equal(metadata.frozen,'1');assert(Object.values(metadata.stylesPreserved).every(Boolean),'原样式定义改变');
  assert.deepEqual(metadata.layoutErrors,[],'导出边框、表头颜色、流程编号单行格式');
  if(!real){
   assert.deepEqual(normal.slice(1).map(row=>row[NORMAL_HEADERS.indexOf('供应商全称')]),['正常供应商1','正常供应商2','正常供应商3','正常供应商4','正常供应商5'],'台账否/空记录保留，台账明确是的谈判甲乙排除');
   const n=saved.Sheets.谈判付款,nh=fields(n),row=(r,key)=>n[X.utils.encode_cell({r,c:nh[key]})]?.v;
   assert.equal(row(1,'已付金额'),0,'计划公式依赖余额时保留原付款情况，避免改变计划');assert.equal(row(1,'剩余付款金额'),300);assert.equal(row(1,'是否结清'),'否');assert.equal(row(2,'已付金额'),0);assert.equal(row(2,'剩余付款金额'),0);assert.equal(row(2,'是否结清'),'是');
   for(const [key,value] of [['付款主体','迈德斯特'],['合同编号','MDST-DGFK20261024010'],['单据号【财务应付单】','AP00030010']])assert.equal(row(1,key),value,'唯一且无冲突的台账来源应补充空字段 '+key);
   assert.equal(negCell(n,'Q2').f,`${negAddress(n,'N2')}-${negAddress(n,'P2')}`);assert.equal(negCell(n,'Q2').v,220,'原付款计划公式结果应基于谈判表本身金额');
   assert.equal(row(1,'是否提交付款申请单'),'已经提交部分');assert.equal(nh['提交付款申请单日期'],undefined);
   assert.equal(row(1,'提交时间汇总'),'2026-09-01-999.00','停用字段保留原人工摘要');
   assert.equal(row(2,'是否提交付款申请单'),'已经提交全部');assert.equal(row(2,'提交时间汇总'),undefined);
   const previewHeaders=await frame.locator('#negotiatedPreview th').allTextContents();assert.equal(await frame.locator('#negotiatedPreview tbody tr').first().locator('td').nth(previewHeaders.indexOf('提交时间汇总')).innerText(),'2026-09-01-999.00');
   for(const [key,value] of [['当前节点','财务审核'],['未操作者','测试审核人'],['流程状态','未归档'],['申请人','李奇'],['流程编号','MDST-DGFK20261024010']])assert.equal(row(1,key),value);
   assert.equal(row(2,'流程编号'),'MDST-DGFK20261024011','零元流程应正常匹配');
   assert.equal(normal[1][NORMAL_HEADERS.indexOf('已付金额')],0);assert.equal(normal[1][NORMAL_HEADERS.indexOf('剩余金额')],100);assert.equal(normal[1][NORMAL_HEADERS.indexOf('是否提交付款申请单')],'已提交');assert.equal(normal[1][NORMAL_HEADERS.indexOf('当前节点')],'财务审核');
   assert.equal(normal[1][NORMAL_HEADERS.indexOf('流程编号')],'MDST-DGFK20261024001');
   assert.deepEqual(previewSubmissions,['2026-10-24-100.00','2026-10-24-101.00','2026-10-24-102.00','',''],'正常付款继续显示匹配申请的日期和金额');
   assert.deepEqual(previewDates,['2026年10月24日','2026年10月24日','2026年10月24日','',''],'正常付款申请日期仍按名称、金额及OA匹配');
   assert.equal(applicationReview.slice(1).filter(row=>!row[5].includes('申请标红核对：')&&!row[5].includes('已付金额同步核对：')&&!row[5].includes('付款进度核对：')).length,1,'原谈判OA空白的唯一匹配补齐列一条复核，标红及实付同步核对单独验证');
   assert(applicationReview.some(row=>String(row[5]).includes('付款计划公式依赖')));assert.equal(await frame.locator('#reviewPreview tbody tr').count(),coreResult.reviewRows.length,'预览包含原OA复核及新增分批标红核对');
   assert.equal(normal[4][NORMAL_HEADERS.indexOf('是否提交付款申请单')],'未申请','未匹配时按最新规则填写未申请，覆盖原是');assert.equal(normal[5][NORMAL_HEADERS.indexOf('是否提交付款申请单')],'未申请','部分金额未精确匹配时填写未申请');
  }else{
   const nh=fields(saved.Sheets.谈判付款),states=X.utils.sheet_to_json(saved.Sheets.谈判付款,{header:1,defval:''}).slice(1).map(row=>row[nh['是否提交付款申请单']]).filter(Boolean);
   assert.deepEqual(states.reduce((counts,state)=>(counts[state]=(counts[state]||0)+1,counts),{}),coreResult.negotiated.rows.reduce((counts,row)=>{const state=row[coreResult.negotiated.headers.indexOf('是否提交付款申请单')]?.v;if(state)counts[state]=(counts[state]||0)+1;return counts;},{}));
   assert.equal(applicationReview.slice(1).filter(row=>row[5].includes('同一流程对应多笔付款')).length,0,'同一流程下唯一名称金额可区分两笔申请，不重复分摊');
   assert.equal(applicationReview.slice(1).filter(row=>row[5].includes('申请超额')).length,0,'明确分类为谈判付款的申请不列入核对表');
   assert.equal(applicationReview.slice(1).filter(row=>row[5].includes('OA 号冲突')).length,0);assert.equal(applicationReview.slice(1).filter(row=>row[5].startsWith('1、重复提交：')).length,1);
   assert.equal(applicationReview[0].includes('候选付款申请'),false);
  }
  await download(2);
  await page.reload({waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();frame=page.frameLocator('iframe[data-tool="funds"]');
  for(const key of ['ledger','applications','oa','negotiated'])await upload(key);
  await frame.locator('#negotiatedSheet option').filter({hasText:selectedName}).first().waitFor({state:'attached'});await frame.locator('#negotiatedSheet').selectOption({label:selectedName});await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();await frame.locator('#normalPreview').waitFor();await resolveKeep();await download(3);
  await page.setViewportSize({width:390,height:844});await page.screenshot({path:out+'/mobile.png',fullPage:true});assert(await frame.locator('#download').isVisible());assert.deepEqual(errors,[]);
  if(!real){
   // Installments linked by the application's payment OA reference are accumulated once per source row.
   const applicationBook=X.read(data.applications,{type:'buffer'}),applicationName=applicationBook.SheetNames[0];
   const fullRows=X.utils.sheet_to_json(applicationBook.Sheets[applicationName],{header:1,defval:''});
   fullRows.find(row=>row[1]==='谈判甲公司'&&row[9]===80)[9]=200;
   for(const [version,extra,state] of [[4,false,'已经提交全部'],[5,true,'已经提交全部']]){
    const rows=fullRows.map(row=>row.slice());if(extra){const duplicate=rows.find(row=>row[1]==='谈判甲公司'&&row[9]===200).slice();duplicate[9]=10;rows.push(duplicate);}
    const changed=X.utils.book_new();X.utils.book_append_sheet(changed,X.utils.aoa_to_sheet(rows),applicationName);
    await upload('applications',Buffer.from(X.write(changed,{type:'buffer',bookType:'xlsx'})));await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();await frame.locator('#download:not([disabled])').waitFor();assert.equal(await pending(),0,'申请超额记入核对表，不阻挡下载');
    const checked=X.read(await download(version),{type:'buffer',cellNF:true,cellStyles:true}),n=checked.Sheets.谈判付款,h=fields(n);
    assert.equal(n[X.utils.encode_cell({r:1,c:h['是否提交付款申请单']})].v,state);assert.equal(n[X.utils.encode_cell({r:1,c:h['提交时间汇总']})].v,'2026-09-01-999.00');compareNegotiated(original.Sheets[selectedName],n);
    const notes=X.utils.sheet_to_json(checked.Sheets.付款申请核对);assert.equal(notes.filter(row=>!row['核对说明'].includes('申请标红核对：')&&!row['核对说明'].includes('已付金额同步核对：')&&!row['核对说明'].includes('付款进度核对：')).length,extra?2:1);
    if(extra){const note=notes.find(row=>row['核对说明'].includes('申请超额'));assert.equal(note['是否提交付款申请单'],'已提交');assert.match(note['核对说明'],/310\.00/);assert.match(note['核对说明'],/300\.00/);}
   }
   // A wrong nonempty OA may match a new flow; a blank original OA excludes the normal record entirely.
   for(const [sourceOA,unmatched,negotiatedMissing] of [['MDST-DGFK20990101999',false],['',false],['MDST-DGFK20261024001',true,false],['MDST-DGFK20261024001',true,true]]){
   const book=X.read(data.ledger,{type:'buffer'});
   book.Sheets['对账明细-李奇'].D2={t:'s',v:sourceOA};
   const retained=['原审核节点','原未操作者','原流程状态','原申请人','原流程编号'];
   if(unmatched)X.utils.sheet_add_aoa(book.Sheets['对账明细-李奇'],[['当前节点','未操作者','流程状态','申请人','流程编号'],retained],{origin:'R1'});
   const changed={...data,ledger:Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}))};
   if(unmatched){
    const oa=X.read(data.oa,{type:'buffer'}),sheet=oa.Sheets[oa.SheetNames[0]];
    for(const address of Object.keys(sheet).filter(key=>/^A\d+$/.test(key))){
     if(sheet[address].v==='MDST-DGFK20261024001')sheet['G'+address.slice(1)]={t:'n',v:999};
     if(sheet[address].v==='MDST-DGFK20261024010'){
      if(negotiatedMissing){sheet[address]={t:'s',v:'MDST-DGFK20990101999'};sheet['G'+address.slice(1)]={t:'n',v:999};}
      else{sheet['G'+address.slice(1)]={t:'n',v:999};sheet['F'+address.slice(1)]={t:'s',v:'不同收款单位'};}
     }
    }
    changed.oa=Buffer.from(X.write(oa,{type:'buffer',bookType:'xlsx'}));
    const apps=X.read(data.applications,{type:'buffer'}),appSheet=apps.Sheets[apps.SheetNames[0]];for(const address of Object.keys(appSheet).filter(key=>/^B\d+$/.test(key)))if(appSheet[address].v==='谈判甲公司')appSheet[address]={t:'s',v:'申请表中不同供应商名称'};changed.applications=Buffer.from(X.write(apps,{type:'buffer',bookType:'xlsx'}));
    const negotiated=X.read(data.negotiated,{type:'buffer',cellNF:true}),n=negotiated.Sheets[selectedName],col=X.utils.decode_range(n['!ref']).e.c+1;
    X.utils.sheet_add_aoa(n,[['当前节点','未操作者','流程状态','申请人','流程编号'],retained],{origin:{r:0,c:col}});
    changed.negotiated=Buffer.from(X.write(negotiated,{type:'buffer',bookType:'xlsx'}));
   }
   const reviewPage=await browser.newPage({viewport:{width:1440,height:1000}});
   try{
    reviewPage.on('pageerror',e=>errors.push(e.message));
    await reviewPage.route('**/*',r=>new URL(r.request().url()).origin===new URL(base).origin?r.continue():r.abort());
    await reviewPage.clock.setFixedTime(new Date('2026-10-24T00:30:00Z'));
    await reviewPage.goto(base,{waitUntil:'networkidle'});await reviewPage.locator('.tool-tab[data-tool="funds"]').click();
    const review=reviewPage.frameLocator('iframe[data-tool="funds"]');
    for(const key of ['ledger','applications','oa','negotiated']){
     await review.locator('#'+FILE_IDS[key]+':not([disabled])').waitFor();
     await review.locator('#'+FILE_IDS[key]).setInputFiles({name:key+'.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:changed[key]});
    }
    await review.locator('#negotiatedSheet option').filter({hasText:selectedName}).first().waitFor({state:'attached'});
    await review.locator('#negotiatedSheet').selectOption({label:selectedName});await review.locator('#analyze:not([disabled])').click();await confirmSummaryHeader(review);
    await review.locator('#download:not([disabled])').waitFor();
    assert.equal(await review.locator('.issue[data-issue-id="oa:对账明细-李奇!2"]').count(),0,'非空原OA可精确匹配，真空白OA保留且不匹配');
    assert.equal(Number(await review.locator('#pendingCount').innerText()),0);
    const previewRows=review.locator('#normalPreview tbody tr');
    assert.equal(await previewRows.count(),5);
    assert.doesNotMatch(await review.locator('#classificationSummary').innerText(),/无对公付款 OA 号未纳入正常付款/);
    if(sourceOA)assert.equal(await previewRows.first().locator('td').nth(NORMAL_HEADERS.indexOf('流程编号')).innerText(),unmatched?'原流程编号':'MDST-DGFK20261024001');
    else {const row=previewRows.filter({hasText:'正常供应商1'});assert.equal(await row.count(),1);assert.equal(await row.locator('td').nth(NORMAL_HEADERS.indexOf('合同编号')).textContent(),'未提交OA');for(const field of ['当前节点','未操作者','流程状态','申请人','流程编号'])assert.equal(await row.locator('td').nth(NORMAL_HEADERS.indexOf(field)).textContent(),'');}
    assert.equal(await previewRows.first().locator('td').nth(NORMAL_HEADERS.indexOf('是否对账')).textContent(),sourceOA?'已对账':'未对账');
    const event=reviewPage.waitForEvent('download');await review.locator('#download').click();const downloaded=await event;
    assert.equal(downloaded.suggestedFilename(),'付款节奏跟进-2026-10-24-V1.xlsx');const target=out+(negotiatedMissing?'/negotiated-oa-missing.xlsx':unmatched?'/oa-unmatched-preserved.xlsx':sourceOA?'/oa-mismatch-auto.xlsx':'/oa-empty-retained.xlsx');await downloaded.saveAs(target);
    const downloadedBook=X.read(await fs.readFile(target),{type:'buffer',cellNF:true,cellStyles:true}),checked=downloadedBook.Sheets.正常付款;
    assert.equal(checked[X.utils.encode_cell({r:1,c:NORMAL_HEADERS.indexOf('是否对账')})].v,sourceOA?'已对账':'未对账');
    if(sourceOA){
     assert.equal(normalCell(checked,'合同编号').v,unmatched?sourceOA:'MDST-DGFK20261024001','唯一匹配纠正OA号，未匹配保留');assert.equal(checked[X.utils.encode_cell({r:1,c:NORMAL_HEADERS.indexOf('流程编号')})].v,unmatched?'原流程编号':'MDST-DGFK20261024001','精确匹配才更新流程编号，未匹配保留原值');
     assert.equal(normalCell(checked,'已付金额').v,0,'OA核对不得改变已付金额');assert.equal(checked[X.utils.encode_cell({r:1,c:NORMAL_HEADERS.indexOf('当前节点')})]?.v??'',unmatched?'原审核节点':'财务审核');
    }else{
     const rows=X.utils.sheet_to_json(checked,{defval:''});assert.equal(rows.length,5);const row=rows.find(row=>row['供应商全称']==='正常供应商1');assert(row);assert.equal(row['合同编号'],'未提交OA');assert.equal(row['是否对账'],'未对账');for(const field of ['当前节点','未操作者','流程状态','申请人','流程编号'])assert.equal(row[field],'');
     assert.equal(normalCell(checked,'剩余金额').f,undefined,'李奇新增空OA记录保留原余额值');
     assert.equal(X.utils.sheet_to_json(downloadedBook.Sheets.付款申请核对).some(row=>row['供应商名称']==='正常供应商1'&&!row['核对说明'].includes('付款进度核对：')),false);
     compareNegotiated(original.Sheets[selectedName],downloadedBook.Sheets.谈判付款);
    }
    if(unmatched){
     assert.equal(await review.locator('.issue[data-issue-id^="oa:"]').count(),0);
     assert.deepEqual(['当前节点','未操作者','流程状态','申请人','流程编号'].map(key=>checked[X.utils.encode_cell({r:1,c:NORMAL_HEADERS.indexOf(key)})].v),retained);
     const n=downloadedBook.Sheets.谈判付款,h=fields(n),expected=retained;
     const previewHeaders=await review.locator('#negotiatedPreview th').allTextContents();
     for(const [index,key] of ['当前节点','未操作者','流程状态','申请人','流程编号'].entries()){
      assert.equal(n[X.utils.encode_cell({r:1,c:h[key]})].v,expected[index]);
      assert.equal(await review.locator('#negotiatedPreview tbody tr').first().locator('td').nth(previewHeaders.indexOf(key)).innerText(),expected[index]);
     }
     assert.equal(negCell(n,'C2')?.v??'',negotiatedMissing?'MDST-DGFK20261024010':'','跨供应商冲突不能沿用台账补入的OA');
     assert.equal(n[X.utils.encode_cell({r:1,c:h['是否提交付款申请单']})]?.v??'',negotiatedMissing?'已经提交部分':'','跨供应商OA冲突保留原提交状态');assert.equal(n[X.utils.encode_cell({r:1,c:h['提交时间汇总']})].v,'2026-09-01-999.00');if(!negotiatedMissing)assert.match(await review.locator('#reviewPreview').innerText(),/OA供应商冲突/);
     assert.equal(negCell(n,'E2').v,0);assert.equal(negCell(n,'N2').v,300);assert.equal(negCell(n,'K2').v,'否');
    }
    assert.deepEqual(errors,[]);
   }finally{await reviewPage.close();}
   }
  }
  if(!real){
   const invalidBook=X.read(data.applications),invalidSheet=invalidBook.Sheets.付款申请汇总;
   for(let r=2;r<=X.utils.decode_range(invalidSheet['!ref']).e.r+1;r++)if(invalidSheet['D'+r]?.v==='MDST-DGFK20261024010')invalidSheet['J'+r]={t:'s',v:'金额待确认'};
   for(const key of ['ledger','applications','oa','negotiated'])await upload(key,key==='applications'?Buffer.from(X.write(invalidBook,{type:'buffer',bookType:'xlsx'})):data[key]);
   await frame.locator('#negotiatedSheet').selectOption({label:selectedName});await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();
   const choice=frame.locator('.issue[data-issue-id^="submission-status:"] select');await choice.waitFor();assert(await frame.locator('#download').isDisabled());
   assert.deepEqual(await choice.locator('option').evaluateAll(opts=>opts.map(o=>o.value).filter(Boolean)),['已经提交全部','已经提交部分','未提交']);
   await frame.locator('#onlyPending').uncheck();
   for(const status of ['已经提交全部','已经提交部分','未提交']){
    await choice.selectOption(status);await frame.locator('#download:not([disabled])').waitFor();
    const event=page.waitForEvent('download');await frame.locator('#download').click();const d=await event,checked=X.read(await fs.readFile(await d.path())),n=checked.Sheets.谈判付款,h=fields(n);
    assert.equal(n[X.utils.encode_cell({r:1,c:h['是否提交付款申请单']})].v,status);
    const states=X.utils.sheet_to_json(n).filter(row=>row['供应商全称']!=='合计').map(row=>row['是否提交付款申请单']);assert(states.every(v=>['已经提交全部','已经提交部分','未提交'].includes(v)));
    assert.equal(negCell(n,'E2').v,0);assert.equal(negCell(n,'N2').v,300);assert.equal(negCell(n,'K2').v,'否');
   }
  }
  if(!real){
   const flagged=X.read(data.ledger,{type:'buffer'});flagged.Sheets['对账明细-李奇'].P2={t:'s',v:'是'};
   const classified=X.read(data.applications,{type:'buffer'}),app=classified.Sheets.付款申请汇总;
   app.K1={t:'s',v:'付款分类'};for(let r=2;r<=X.utils.decode_range(app['!ref']).e.r+1;r++)app['K'+r]={t:'s',v:String(app['B'+r]?.v).startsWith('谈判')?'谈判付款':'正常付款'};app['!ref']='A1:K'+(X.utils.decode_range(app['!ref']).e.r+1);
   for(const key of ['ledger','applications','oa','negotiated'])await upload(key,key==='ledger'?Buffer.from(X.write(flagged,{type:'buffer',bookType:'xlsx'})):key==='applications'?Buffer.from(X.write(classified,{type:'buffer',bookType:'xlsx'})):data[key]);
   await frame.locator('#negotiatedSheet').selectOption({label:selectedName});await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();await frame.locator('#download:not([disabled])').waitFor();
   const rows=frame.locator('#normalPreview tbody tr');assert.equal(await rows.count(),4);assert.equal(await rows.filter({hasText:'正常供应商1'}).count(),0,'台账改为是后即使申请分类正常也应排除');
   assert.match(await frame.locator('#classificationSummary').innerText(),/3 条[^；。\n]*谈判付款/);
   const event=page.waitForEvent('download');await frame.locator('#download').click();const d=await event,checked=X.read(await fs.readFile(await d.path()),{type:'buffer',cellNF:true,cellStyles:true});
   assert.deepEqual(X.utils.sheet_to_json(checked.Sheets.正常付款).map(row=>row['供应商全称']),['正常供应商2','正常供应商3','正常供应商4','正常供应商5']);
   compareNegotiated(original.Sheets[selectedName],checked.Sheets.谈判付款);assert.equal(X.utils.sheet_to_json(checked.Sheets.谈判付款).some(row=>row['供应商全称']==='正常供应商1'),false,'不得自动新增谈判明细');
   assert.equal(normalCell(checked.Sheets.正常付款,'剩余金额').f,`${X.utils.encode_col(NORMAL_HEADERS.indexOf('本次申请付款金额'))}2-${X.utils.encode_col(NORMAL_HEADERS.indexOf('已付金额'))}2`,'排除记录后余额公式仍对应实际行');assert.deepEqual(errors,[]);
  }
  if(!real){
   const withoutFinance=X.read(data.negotiated),grid=X.utils.sheet_to_json(withoutFinance.Sheets[selectedName],{header:1,defval:''}),removed=grid[0].indexOf('单据号【财务应付单】');
   assert(removed>=0);withoutFinance.Sheets[selectedName]=X.utils.aoa_to_sheet(grid.map(row=>row.filter((_,c)=>c!==removed)));
   for(const key of ['ledger','applications','oa','negotiated'])await upload(key,key==='negotiated'?Buffer.from(X.write(withoutFinance,{type:'buffer',bookType:'xlsx'})):data[key]);
   await frame.locator('#negotiatedSheet').selectOption({label:selectedName});await frame.locator('#analyze:not([disabled])').click();await confirmSummaryHeader();await frame.locator('#normalPreview').waitFor();await resolveKeep();
   for(const id of ['normalPreview','negotiatedPreview'])assert(!(await frame.locator('#'+id+' th').allTextContents()).includes('单据号【财务应付单】'));
   const event=page.waitForEvent('download');await frame.locator('#download').click();const d=await event,checked=X.read(await fs.readFile(await d.path()));
   for(const name of ['正常付款','谈判付款'])assert(!Object.keys(fields(checked.Sheets[name])).includes('单据号【财务应付单】'));
   assert.deepEqual(checked.SheetNames,saved.SheetNames);assert.equal(fields(checked.Sheets['谈判付款-反馈'])['单据号【财务应付单】'],7,'其他原sheet的已有列保留');
   assert.equal(normalCell(checked.Sheets.正常付款,'剩余金额').f,undefined,'李奇保留台账原余额值');assert.deepEqual(errors,[]);
  }
  console.log(JSON.stringify({status:'PASS',real,initialPending,normalRows:normal.length-1,applicationReviewRows:applicationReview.length-1,output:out,metadata}));
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exit(1);});
