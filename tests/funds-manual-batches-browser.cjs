const assert=require('node:assert/strict'),fs=require('node:fs/promises'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixture,book,AH,ID}=require('./funds-progress-fixtures.cjs');
const MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const write=value=>Buffer.from(X.write(value,{type:'buffer',bookType:'xlsx'}));
const read=bytes=>X.read(bytes,{type:'buffer',cellNF:true,cellStyles:true});
const fill=cell=>(cell?.s?.fgColor?.rgb||'').replace(/^FF(?=.{6}$)/,'');
const manualNote=[
 '批次（付款节奏跟进）：共3批，第2批',
 '申请日期（付款节奏跟进）：2026年11月3日（批次归属待核对）',
 'OA备注时间（付款节奏跟进）：已备注，时间未填',
 '付款时间（付款节奏跟进）：2026年11月26日支付',
 '人工附注：请保留这段说明',
].join('\n');
const ambiguous=/同额批次缺少唯一付款归属|同额分批已全部对应其他申请|明确批号与原申请日期批注冲突|重复提交/;

(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8948/';
 const outDir=process.env.QA_OUT||'/private/tmp/funds-manual-batches-browser';await fs.mkdir(outDir,{recursive:true});
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage({viewport:{width:1600,height:1000},acceptDownloads:true}),errors=[];
  page.on('pageerror',error=>errors.push(error.message));await page.clock.setFixedTime(new Date('2026-11-30T02:00:00Z'));
  await page.route('**/*',route=>new URL(route.request().url()).origin===new URL(base).origin?route.continue():route.abort());
  await page.goto(base,{waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
  const frame=page.frameLocator('iframe[data-tool="funds"]');await frame.locator('#ledgerFile').waitFor();
  const input=fixture(),source=input.negotiated.book.Sheets[input.negotiated.book.SheetNames[0]];
  source.N2.v=40;source.P1={t:'n',v:46342,z:C.DATE_FORMAT};source.P2={t:'n',v:20};source['!ref']='A1:P2';
  source.J2.v='1、11月2日－40\n2、11月9日－40\n3、11月16日－20';source.K2={t:'n',v:100,f:'SUM(M2:N2,P2)'};
  source.M2.c=[{a:'人工',t:'申请日期（付款节奏跟进）：2026年11月1日'}];
  source.N2.c=[{a:'人工',t:'申请日期（付款节奏跟进）：2026年11月3日'}];
  const makeApplications=(firstPaid,secondPaid)=>book('付款申请汇总',[[...AH,'是否OA备注','是否已付款'],
   ['2026-11-01','合成供应商1','迈德斯特',ID(1),40,'谈判付款-谈判付款表','是',firstPaid],
   ['2026-11-03','合成供应商1','迈德斯特',ID(1),40,'谈判付款-谈判付款表','是',secondPaid],
  ]);
  input.applications.book=makeApplications('否','是');
  async function upload(role,bytes=write(input[role].book),name=input[role].name){await frame.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:MIME,buffer:bytes});}
  async function analyze(){
   await frame.locator('#analyze:not([disabled])').click();
   try{await frame.locator('#download:not([disabled])').waitFor({timeout:15000});}
   catch(error){throw new Error('整理未允许下载：'+await frame.locator('#issueList').innerText(),{cause:error});}
   assert.equal(await frame.locator('#pendingCount').innerText(),'0');
  }
  async function download(label){
   const event=page.waitForEvent('download');await frame.locator('#download').click();const file=await event;
   assert.match(file.suggestedFilename(),/^付款节奏跟进-2026-11-30-V\d+\.xlsx$/);
   const bytes=await fs.readFile(await file.path());await fs.writeFile(path.join(outDir,label+'.xlsx'),bytes);return bytes;
  }
  async function preview(color){
   const cells=await frame.locator('#negotiatedPreview tbody tr').first().evaluate(row=>[...row.cells].map(cell=>({text:cell.textContent,title:cell.title,color:getComputedStyle(cell).backgroundColor})));
   assert.equal(cells[16].title,manualNote,'人工批注在预览逐字保留');
   assert.equal(cells[16].color,color==='00FF00'?'rgb(0, 255, 0)':'rgb(255, 0, 0)','人工底色在预览保留');
   assert.equal(cells[15].color,'rgb(255, 0, 0)','其他格继续按最新申请状态标红');
   assert.match(cells[15].title,/付款时间（付款节奏跟进）：2026年11月27日/);
   const progress=await frame.locator('#progressPreview tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].map(cell=>cell.textContent)));
   assert.equal(progress.length,2);assert.deepEqual(progress.map(row=>row[C.PROGRESS_HEADERS.indexOf('是否已付款')]),['已付款','未付款']);
   assert.deepEqual(progress.map(row=>row[C.PROGRESS_HEADERS.indexOf('申请付款金额')]),['40.00','40.00']);
   assert.doesNotMatch(await frame.locator('#reviewPreview').innerText(),ambiguous,'完整人工批注应唯一定位第二批');
  }
  function verify(bytes,color){
   const output=read(bytes),sheet=output.Sheets.谈判付款;
   assert.deepEqual(output.SheetNames,C.OUTPUT_SHEETS);
   assert.equal(sheet.Q2.c.map(comment=>comment.t).join('\n'),manualNote,'导出批注逐字保留，包括旧后缀和人工附注');
   assert.equal(fill(sheet.Q2),color,'导出保留手工底色，不恢复原工具色或重新标色');
   assert.equal(fill(sheet.P2),'FF0000');assert.match(sheet.P2.c[0].t,/付款时间（付款节奏跟进）：2026年11月27日/);
   assert.notEqual(fill(sheet.S2),'FF0000');assert.notEqual(fill(sheet.S2),'FFFF00');
   assert.deepEqual([sheet.P2.v,sheet.Q2.v,sheet.S2.v],[40,40,20]);assert.equal(sheet.E2.v,100);assert.equal(sheet.J2.v,100);assert.equal(sheet.J2.f,'E2-I2');assert.equal(sheet.N2.f,'SUM(P2:Q2,S2)');assert.equal(sheet.N2.v,100);
   assert.equal(sheet.L2.c[0].t,'保留原批注');
   const progress=X.utils.sheet_to_json(output.Sheets.付款进度整理,{defval:''});
   assert.equal(progress.length,2);assert.deepEqual(progress.map(row=>row.申请付款金额),[40,40]);assert.deepEqual(progress.map(row=>row.是否已付款),['已付款','未付款'],'人工付款批注和红底均不能改写申请汇总的付款状态');
   assert.deepEqual(progress.map(row=>row.付款来源),['谈判付款表-谈判付款','谈判付款表-谈判付款']);
   assert.deepEqual(progress.map(row=>row.应付时间),['2026年11月6日','2026年11月6日']);
   assert.equal(fill(output.Sheets.付款进度整理.M2),'FF0000');assert.notEqual(fill(output.Sheets.付款进度整理.M3),'FF0000');
   assert.doesNotMatch(JSON.stringify(X.utils.sheet_to_json(output.Sheets.付款申请核对,{defval:''})),ambiguous);
  }
  async function manuallyEdit(bytes,color,{address='Q2',note=manualNote,marker='FFFF0000'}={}){
   return Buffer.from(await frame.locator('body').evaluate(async(_,{bytes,color,note,address,marker})=>{
    const zip=await JSZip.loadAsync(new Uint8Array(bytes)),parser=new DOMParser(),serializer=new XMLSerializer();
    const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main',relNs='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const parse=text=>parser.parseFromString(text,'application/xml'),all=(doc,name)=>[...doc.getElementsByTagNameNS('*',name)];
    const resolve=(from,target)=>new URL(target,'https://xlsx.invalid/'+from).pathname.slice(1);
    const workbook=parse(await zip.file('xl/workbook.xml').async('string')),relations=all(parse(await zip.file('xl/_rels/workbook.xml.rels').async('string')),'Relationship');
    const entry=all(workbook,'sheet').find(sheet=>sheet.getAttribute('name')==='谈判付款'),id=entry.getAttributeNS(relNs,'id');
    const sheetPath=resolve('xl/workbook.xml',relations.find(rel=>rel.getAttribute('Id')===id).getAttribute('Target'));
    const sheet=parse(await zip.file(sheetPath).async('string')),styles=parse(await zip.file('xl/styles.xml').async('string'));
    const cells=new Map(all(sheet,'c').map(cell=>[cell.getAttribute('r'),cell])),xfs=all(styles,'cellXfs')[0],fills=all(styles,'fills')[0];
    const original=xfs.children[Number(cells.get(address).getAttribute('s')||0)],parent=original.getAttribute('xfId');
    if(!all(styles,'cellStyle').some(style=>style.getAttribute('xfId')===parent&&(style.getAttribute('name')||'').startsWith('GYLSJQX_FUNDS_APPLIED_V3_'+marker+'_')))throw Error('首次导出缺少预期工具样式：'+address);
    const fill=styles.createElementNS(ns,'fill'),pattern=styles.createElementNS(ns,'patternFill');pattern.setAttribute('patternType','solid');
    for(const name of ['fgColor','bgColor']){const node=styles.createElementNS(ns,name);node.setAttribute('rgb','FF'+color);pattern.append(node);}fill.append(pattern);
    const fillId=fills.children.length;fills.append(fill);fills.setAttribute('count',fills.children.length);
    const changed=original.cloneNode(true);changed.setAttribute('fillId',fillId);changed.setAttribute('applyFill','1');cells.get(address).setAttribute('s',xfs.children.length);xfs.append(changed);xfs.setAttribute('count',xfs.children.length);
    const slash=sheetPath.lastIndexOf('/'),relsPath=sheetPath.slice(0,slash+1)+'_rels/'+sheetPath.slice(slash+1)+'.rels';
    const commentRel=all(parse(await zip.file(relsPath).async('string')),'Relationship').find(rel=>rel.getAttribute('Type')===relNs+'/comments');
    if(!commentRel)throw Error('首次导出缺少批注关系');
    const commentPath=resolve(sheetPath,commentRel.getAttribute('Target')),comments=parse(await zip.file(commentPath).async('string'));
    const comment=all(comments,'comment').find(comment=>comment.getAttribute('ref')===address);if(!comment)throw Error('首次导出缺少批注：'+address);
    const text=all(comment,'text')[0],value=comments.createElementNS(ns,'t');value.setAttribute('xml:space','preserve');value.textContent=note;text.replaceChildren(value);
    zip.file(commentPath,serializer.serializeToString(comments));zip.file(sheetPath,serializer.serializeToString(sheet));zip.file('xl/styles.xml',serializer.serializeToString(styles));
    return [...await zip.generateAsync({type:'uint8array'})];
   },{bytes:[...bytes],color,note,address,marker}));
  }

  for(const role of ['ledger','applications','oa','negotiated'])await upload(role);await analyze();
  const first=await download('initial-tool-styles'),firstBook=read(first);
  assert.equal(fill(firstBook.Sheets.谈判付款.P2),'FFFF00');assert.equal(fill(firstBook.Sheets.谈判付款.Q2),'FF0000');
  input.applications.book=makeApplications('2026-11-27','否');await upload('applications');
  for(const color of ['00FF00','FF0000']){
   const edited=await manuallyEdit(first,color);await fs.writeFile(path.join(outDir,'manual-'+color+'.xlsx'),edited);
   const editedCell=read(edited).Sheets.谈判付款.Q2;assert.equal(fill(editedCell),color);assert.equal(editedCell.c[0].t,manualNote);
   await upload('negotiated',edited,'人工批注-'+color+'.xlsx');await analyze();await preview(color);
   const exported=await download('preserved-'+color);verify(exported,color);await preview(color);
   await upload('negotiated',exported,'再次上传-'+color+'.xlsx');await analyze();await preview(color);
   const repeated=await download('repeated-'+color);verify(repeated,color);await preview(color);
  }
  const dateOnly='申请日期（付款节奏跟进）：2026年11月1日（批次归属待核对）\n付款时间（付款节奏跟进）：2026年11月26日';
  let redOnly=await manuallyEdit(first,'FF0000',{address:'P2',note:dateOnly,marker:'FFFFFF00'});
  redOnly=await manuallyEdit(redOnly,'FF0000',{note:'申请日期（付款节奏跟进）：2026年11月3日（批次归属待核对）'});
  input.applications.book=book('付款申请汇总',[[...AH,'是否已付款'],['2026-11-01','合成供应商1','迈德斯特',ID(1),40,'谈判付款-谈判付款表','2026-11-26']]);
  await upload('applications');
  for(let round=0;round<2;round++){
   await upload('negotiated',redOnly,'仅手动标红.xlsx');await analyze();
   assert.match(await frame.locator('#reviewPreview').innerText(),/同额批次缺少唯一付款归属/,'人工红色不能消除批次归属核对');
   const cells=frame.locator('#negotiatedPreview tbody tr').first().locator('td');
   assert.equal(await cells.nth(15).evaluate(cell=>getComputedStyle(cell).backgroundColor),'rgb(255, 0, 0)','只改底色时预览也保留红色');
   redOnly=await download('manual-red-only-'+round);
   const output=read(redOnly);assert.equal(fill(output.Sheets.谈判付款.P2),'FF0000');assert.equal(output.Sheets.谈判付款.P2.v,40);
   assert.deepEqual(X.utils.sheet_to_json(output.Sheets.付款进度整理).map(row=>row.是否已付款),['已付款']);
  }
  await frame.locator('#negotiatedPreviewSection').scrollIntoViewIfNeeded();await frame.locator('#negotiatedPreview').evaluate(el=>{el.scrollLeft=el.scrollWidth;});
  await frame.locator('#negotiatedPreviewSection').screenshot({path:path.join(outDir,'manual-batch-preview.png')});
  // The two equal plans are in December and January. Both applications are made in the preceding month.
  delete source.M2.c;delete source.N2.c;
  source.M1={t:'s',v:'2026-11-30'};source.N1={t:'s',v:'2026-12-28'};
  source.J2.v='11月26日－20\n12月10日－40\n2027年1月7日－40';
  const sameName=path.join(await fs.mkdtemp(path.join(outDir,'source-')),'付款单申请汇总.xlsx');
  const savePayment=async paid=>fs.writeFile(sameName,write(book('付款申请汇总',[
   [...AH,'是否已付款','应付时间'],
   ['2026-11-30','合成供应商1','迈德斯特',ID(1),40,'谈判付款-谈判付款表',paid,'2026-12-10']
  ])));
  await upload('negotiated');
  const inputFile=frame.locator('#applicationsFile');
  await savePayment('');await inputFile.setInputFiles(sameName);
  await frame.locator('#applicationsInfo').filter({hasText:'空白 1 条'}).waitFor();
  await savePayment('2026-12-21');
  await frame.locator('#analyze:not([disabled])').click();
  await frame.locator('#applicationsInfo.file-error').filter({hasText:'请重新选择最新文件'}).waitFor({timeout:5000});
  assert(await frame.locator('#download').isDisabled());
  await inputFile.setInputFiles(sameName);await analyze();
  const cells=frame.locator('#negotiatedPreview tbody tr').first().locator('td');
  assert.equal(await cells.nth(15).evaluate(c=>getComputedStyle(c).backgroundColor),'rgb(255, 0, 0)');
  assert.match(await cells.nth(15).getAttribute('title'),/2026年12月21日/);
  const result=read(await download('paid-month')),s=result.Sheets.谈判付款;
  assert.equal(fill(s.P2),'FF0000');assert.notEqual(fill(s.Q2),'FF0000');
  assert.match(s.P2.c[0].t,/付款时间（付款节奏跟进）：2026年12月21日/);
  assert.equal(result.Sheets.付款进度整理.M2.v,'已付款');
  assert.deepEqual(X.utils.sheet_to_json(result.Sheets.谈判付款付款表付款节奏).map(row=>row.是否已付款),['待核对','是','待核对']);
  assert.doesNotMatch(await frame.locator('#reviewPreview').innerText(),ambiguous);
  assert.deepEqual(errors,[]);console.log(JSON.stringify({status:'PASS',base,outDir,manualNotesPreserved:true,nativeToolStylesExercised:true,greenAndRedPreserved:true,oldAmbiguousSuffixResolved:true,otherCellsStillUpdated:true,applicationPaymentStateAuthoritative:true,reuploadPreserved:true,errors}));
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
