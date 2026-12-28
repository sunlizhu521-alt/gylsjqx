const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const X = require('../vendor/xlsx.full.min.js'), C = require('../funds-core.js');
const base = process.env.QA_URL || 'http://127.0.0.1:8963/';
const FLOW = ['当前节点','未操作者','流程状态','申请人','流程编号'];
const LH = ['登记月份','供应商名称','付款主体','对公付款0A流程号','开票时间','开票金额','摘要','申请付款金额','应付款时间','单据号【财务应付单】','OA合同编号','合同总金额','已付金额','是否结清','剩余金额','是否谈判付款','是否提交付款申请单',...FLOW,'预估付款时间','账期'];
const AH = ['申请日期','供应商名称','付款主体','流程编码','申请付款金额','付款分类'];
const OH = ['流程编号','收款单位','付款金额',...FLOW.slice(0,4)];
const DATE_HEADERS = new Set(['登记月份','应付时间','预估时间','开票时间','申请日期','申请付款的日期']);
function normalGrid(sheet) {
  const grid=X.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true});
  return grid.map((row,r)=>r?row.map((value,c)=>DATE_HEADERS.has(grid[0][c])&&sheet[X.utils.encode_cell({r,c})]?.t==='n'?X.utils.format_cell(sheet[X.utils.encode_cell({r,c})]):value):row);
}
function normalRecords(sheet) { const [headers,...rows]=normalGrid(sheet);return rows.map(row=>Object.fromEntries(headers.map((header,c)=>[header,row[c]]))); }
function normalCell(sheet,name,header) {
  const grid=X.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true}),r=grid.findIndex((row,index)=>index&&row[grid[0].indexOf('供应商全称')]===name);
  assert(r>0,'应找到正常付款记录：'+name);return sheet[X.utils.encode_cell({r,c:grid[0].indexOf(header)})];
}
function assertNativeDate(sheet,name,header,iso,format) {
  const cell=normalCell(sheet,name,header);assert.equal(cell.t,'n',name+' '+header+'保存为数值日期');
  assert(Number.isFinite(cell.v));assert(X.SSF.is_date(cell.z),name+' '+header+'使用日期格式');
  if(iso)assert.equal(X.SSF.format('yyyy-mm-dd',cell.v),iso);
  if(format)assert.equal(cell.z,format);
}
const encode = book => Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
const flowCode = n => 'MDST-DGFK20261114' + String(n).padStart(3,'0');
function append(book,name,headers,records) { X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...records.map(row=>headers.map(header=>row[header] ?? ''))]),name); }
function row(name,amount,flag,oa,due,extra={}) {
  return {'登记月份':'2026-11-01','供应商名称':name,'付款主体':'合成主体','对公付款0A流程号':oa,'开票时间':'2026-11-01','开票金额':amount,'摘要':name,'申请付款金额':amount,'应付款时间':due,'单据号【财务应付单】':'','OA合同编号':'合同-'+name,'合同总金额':amount,'已付金额':0,'是否结清':amount===0?'是':'否','剩余金额':amount,'是否谈判付款':flag,'是否提交付款申请单':'旧申请状态',...Object.fromEntries(FLOW.map(key=>[key,'原'+key])),'预估付款时间':'2027-01-01',...extra};
}
function fixture() {
  const records = {
    李奇: [row('空OA唯一候选',100,'否','','2026-11-30',{'合同总金额':1000,'已付金额':300,'剩余金额':700,'是否结清':'否'}),row('空白分类多候选',101,'　\n','　','2026-11-21'),row('谈判无OA排除',201,'是','','2026-11-05'),row('谈判有OA排除',202,'是',flowCode(202),'2026-11-06'),row('月底先录入',106,'否','','2026-10-31'),row('调整后同申请周',107,'否','','2026-10-20')],
    徐英: [row('有OA已结清',102,'否',flowCode(102),'2026-11-22',{'已付金额':102,'剩余金额':0,'是否结清':'承兑结清'}),row('零额缺日期',0,'','','')],
    邢芳芳: [row('台账否命中谈判表',103,'否','','月底协商')],
    操思敏: [row('台账空申请分类谈判',104,'',flowCode(104),'2026-11-24')],
    孙立柱: [row('别名表头本行日期',105,'否','','2026-11-25')]
  };
  const ledger=X.utils.book_new();
  for(const name of C.PEOPLE){
    const aliases=name==='孙立柱'?LH.map(h=>h==='应付款时间'?'应付时间':h==='对公付款0A流程号'?'对公付款OA流程号':h):LH;
    const sheet=X.utils.aoa_to_sheet([aliases,...records[name].map(record=>LH.map(header=>record[header]??''))]);
    if(name==='李奇'){sheet['!merges']=[{s:{r:3,c:15},e:{r:4,c:15}}];delete sheet.P5;}
    for(let r=1;r<=records[name].length;r++)sheet['X'+(r+1)]={t:'n',v:records[name][r-1]['申请付款金额']===0?0:30};
    if(name==='徐英')sheet.W3={t:'n',v:46388,f:'DATE(2027,1,1)',z:'yyyy-mm-dd'};
    X.utils.book_append_sheet(ledger,sheet,'对账明细-'+name);
  }
  const applications=X.utils.book_new();append(applications,'付款申请汇总',AH,[
    {'申请日期':'2026-10-10','供应商名称':'空OA唯一候选','付款主体':'合成主体','流程编码':flowCode(100),'申请付款金额':100,'付款分类':'正常付款'},
    {'申请日期':'2026-10-12','供应商名称':'台账空申请分类谈判','付款主体':'合成主体','流程编码':flowCode(104),'申请付款金额':104,'付款分类':'谈判付款'}
  ]);
  const oa=X.utils.book_new();append(oa,'Sheet0',OH,[[100,'空OA唯一候选',100],[101,'空白分类多候选',101],[111,'空白分类多候选',101],[102,'有OA已结清',102],[103,'台账否命中谈判表',103],[104,'台账空申请分类谈判',104],[105,'别名表头本行日期',105],[202,'谈判有OA排除',202]].map(([id,name,amount])=>({'流程编号':flowCode(id),'收款单位':name,'付款金额':amount,'当前节点':'财务审核','未操作者':'合成人员','流程状态':'未归档','申请人':'合成申请人'})));
  const negotiated=X.utils.book_new();append(negotiated,'谈判付款',[...LH,'是否谈判分批'],[row('台账否命中谈判表',103,'是',flowCode(103),'2026-12-31',{'是否提交付款申请单':'未提交','是否谈判分批':'是'})]);
  negotiated.Sheets.谈判付款.X2={t:'s',v:'旧账期90天'};
  return {ledger,applications,oa,negotiated,records};
}
(async()=>{
  const data=fixture(),browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
  try {
    const page=await browser.newPage({acceptDownloads:true}),errors=[];
    page.on('pageerror',error=>errors.push(error.message));
    await page.route('**/*',route=>new URL(route.request().url()).origin===new URL(base).origin?route.continue():route.abort());
    await page.goto(base,{waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
    const frame=page.frameLocator('iframe[data-tool="funds"]');
    async function upload(role,book=data[role]) { await frame.locator('#'+role+'File:not([disabled])').setInputFiles({name:'合成-'+role+'.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:encode(book)}); }
    async function analyze() { await frame.locator('#analyze:not([disabled])').click();await frame.locator('#normalPreview').waitFor(); }
    async function download() { await frame.locator('#download:not([disabled])').waitFor({timeout:60000});const wait=page.waitForEvent('download');await frame.locator('#download').click();const file=await wait;assert.match(file.suggestedFilename(),/^付款节奏跟进-\d{4}-\d{2}-\d{2}-V\d+\.xlsx$/);return X.read(await fs.readFile(await file.path()),{cellStyles:true,cellNF:true}); }
    for(const role of ['ledger','applications','oa','negotiated'])await upload(role);
    await analyze();const book=await download(),sheet=book.Sheets.正常付款,grid=normalGrid(sheet),headers=grid[0],rows=grid.slice(1),col=key=>headers.indexOf(key),find=name=>rows.find(row=>row[col('供应商全称')]===name);
    assert.deepEqual(headers,C.NORMAL_HEADERS);assert.deepEqual(headers.slice(0,8),C.PAYMENT_HEADERS);assert.equal(rows.length,9);assert.deepEqual(sheet['!merges']||[],[],'正常付款逐行分类，输出不带源分类合并');
    assert(!find('谈判无OA排除'));assert(!find('谈判有OA排除'));
    const expectedDates={'空OA唯一候选':'2026年11月25日','空白分类多候选':'2026年11月21日','有OA已结清':'2026年11月22日','零额缺日期':'','台账否命中谈判表':'月底协商','台账空申请分类谈判':'2026年11月24日','别名表头本行日期':'2026年11月25日','月底先录入':'2026年10月25日','调整后同申请周':'2026年10月20日'};
    const originalAmounts=Object.fromEntries(Object.values(data.records).flat().map(record=>[record['供应商名称'],record['申请付款金额']]));
    const blankNames=['空OA唯一候选','空白分类多候选','零额缺日期','台账否命中谈判表','别名表头本行日期','月底先录入','调整后同申请周'];
    for(const [name,expected] of Object.entries(expectedDates)){
      const record=find(name);assert(record,name+'应纳入');assert.equal(record[col('应付时间')],expected,name+'应付时间取台账本行并将月底调整为25日');assert.equal(record[col('本次申请付款金额')],originalAmounts[name]);assert.equal(record[col('预估时间')],name==='零额缺日期'?'2027年1月1日':'');
      const excelRow=rows.indexOf(record)+2;
      if(record[col('对接人')]==='李奇')assert.equal(sheet[X.utils.encode_cell({r:excelRow-1,c:col('剩余金额')})].f,undefined,'李奇保留原余额值，不使用申请金额重算');
      else assert.equal(sheet[X.utils.encode_cell({r:excelRow-1,c:col('剩余金额')})].f,`${X.utils.encode_col(col('本次申请付款金额'))}${excelRow}-${X.utils.encode_col(col('已付金额'))}${excelRow}`,'其他人余额公式跟随实际行');
      if(blankNames.includes(name)){assert.equal(record[col('合同编号')],'未提交OA');assert.equal(record[col('是否对账')],'未对账');for(const field of FLOW)assert.equal(record[col(field)],'',name+'不填'+field);}
    }
    assert.deepEqual(['合同总金额','已付金额','剩余金额','是否结清'].map(h=>find('空OA唯一候选')[col(h)]),[1000,300,700,'否']);
    assert.equal(find('有OA已结清')[col('合同编号')],flowCode(102));assert.equal(find('有OA已结清')[col('流程编号')],flowCode(102));assert.equal(find('有OA已结清')[col('已付金额')],102);assert.equal(find('有OA已结清')[col('剩余金额')],0);
    assert.equal(find('有OA已结清')[col('是否结清')],'是','承兑结清按已结清处理');
    assert.equal(find('零额缺日期')[col('本次申请付款金额')],0);assert.equal(find('零额缺日期')[col('是否结清')],'是');assert.equal(find('零额缺日期')[col('申请付款的日期')],'2026/12/21周');
    for(const [name,header,iso] of [['空OA唯一候选','应付时间','2026-11-25'],['零额缺日期','预估时间','2027-01-01'],['空OA唯一候选','开票时间','2026-11-01'],['空OA唯一候选','登记月份','2026-11-01'],['空OA唯一候选','申请日期','2026-10-10']])assertNativeDate(sheet,name,header,iso);
    assert.equal(find('空OA唯一候选')[col('登记月份')],'2026年11月');assert.equal(find('空OA唯一候选')[col('开票时间')],'2026年11月1日');assert.equal(find('空OA唯一候选')[col('申请日期')],'2026年10月10日');
    assert.equal(normalCell(sheet,'零额缺日期','应付时间')?.v??'','');assert.equal(normalCell(sheet,'空OA唯一候选','预估时间')?.v??'','');assert.equal(normalCell(sheet,'有OA已结清','申请日期')?.v??'','');
    assert.equal(normalCell(sheet,'台账否命中谈判表','应付时间').t,'s');assert.equal(normalCell(sheet,'台账否命中谈判表','应付时间').v,'月底协商');
    assert.equal(find('空OA唯一候选')[col('是否提交付款申请单')],'已提交','纸质申请与OA号独立');
    assert.equal(find('台账空申请分类谈判')[col('是否提交付款申请单')],'未申请','申请分类不改变台账纳入，只影响申请归属');
    const expectedOrder=['月底先录入','调整后同申请周','空白分类多候选','有OA已结清','空OA唯一候选','台账空申请分类谈判','别名表头本行日期','零额缺日期','台账否命中谈判表'];
    assert.deepEqual(rows.map(row=>row[col('供应商全称')]),expectedOrder,'按调整后的申请周排序，同周保持源序');
    for(const [name,week] of [['月底先录入','2026/10/12周'],['调整后同申请周','2026/10/12周'],['空OA唯一候选','2026/11/16周']]){
      const record=find(name);assert.equal(record[col('申请付款的日期')],week);assertNativeDate(sheet,name,'应付时间');assertNativeDate(sheet,name,'申请付款的日期',week.slice(0,-1).replaceAll('/','-'),'yyyy/mm/dd"周"');
    }
    const preview=await frame.locator('#normalPreview tbody tr').evaluateAll(nodes=>nodes.map(row=>[...row.cells].map(cell=>cell.textContent)));
    assert.deepEqual(preview.map(row=>row[col('供应商全称')]),expectedOrder,'预览与导出排序一致');
    assert.equal(preview.find(row=>row[col('供应商全称')]==='有OA已结清')[col('是否结清')],'是','承兑结清预览与下载一致');
    for(const record of rows){const shown=preview.find(row=>row[col('供应商全称')]===record[col('供应商全称')]);for(const key of ['合同编号','付款事由',...DATE_HEADERS,...FLOW])assert.equal(shown[col(key)],String(record[col(key)]));}
    for(const [r,record] of rows.entries())assert.equal(preview.find(row=>row[col('供应商全称')]===record[col('供应商全称')])[col('本次申请付款金额')],X.utils.format_cell(sheet[X.utils.encode_cell({r:r+1,c:col('本次申请付款金额')})]),'金额列预览和导出格式一致');
    const redRow=rows.indexOf(find('空OA唯一候选'))+2;
    assert(/^FF0000$/.test(sheet['A'+redRow].s.fgColor.rgb),'已匹配纸质申请行标红，排序后跟随记录');
    assert.equal(book.Sheets.谈判付款.G2.v,'2026-12-31','谈判原应付日期保留');
    assert.equal(book.Sheets.谈判付款.H2.v,'票到30天','谈判账期按供应商取台账，覆盖旧账期');
    assert.equal(await frame.locator('#negotiatedPreview tbody tr').first().locator('td').nth(7).innerText(),'票到30天');
    for(const record of rows)assert.equal(record[col('账期')],record[col('本次申请付款金额')]===0?'票到0天':'票到30天');
    for(const shown of preview)assert.equal(shown[col('账期')],shown[col('供应商全称')]==='零额缺日期'?'票到0天':'票到30天');
    const progress=X.utils.sheet_to_json(book.Sheets.付款进度整理,{defval:''});assert.equal(progress.find(row=>row.供应商名称==='空OA唯一候选').应付时间,'','付款进度的台账匹配规则不变，原OA号空白时不借用正常付款的日期');
    assert.equal(data.ledger.Sheets['对账明细-李奇'].I2.v,'2026-11-30');assert.equal(data.ledger.Sheets['对账明细-李奇'].I6.v,'2026-10-31','上传源台账不改写');
    assert.equal(await frame.locator('#pendingCount').innerText(),'0');
    assert.doesNotMatch(await frame.locator('#classificationSummary').innerText(),/无对公付款 OA 号未纳入/);

    const directory=X.utils.book_new();append(directory,'供应商名录',['供应商全称','账期'],[{'供应商全称':'台账否命中谈判表','账期':60},{'供应商全称':'有OA已结清','账期':90}]);
    await upload('supplierDirectory',directory);assert(await frame.locator('#download').isDisabled());await analyze();
    let directoryOutput=await download();assert.equal(directoryOutput.Sheets.谈判付款.H2.v,'票到60天');
    assert.equal(normalRecords(directoryOutput.Sheets.正常付款).find(r=>r.供应商全称==='有OA已结清').账期,'票到90天');
    assert.equal(normalRecords(directoryOutput.Sheets.正常付款).find(r=>r.供应商全称==='空OA唯一候选').账期,'票到30天','名录未匹配时沿用本行台账');
    await page.locator('.tool-tab:not([data-tool="funds"])').first().click();await page.locator('.tool-tab[data-tool="funds"]').click();
    assert.match(await frame.locator('#supplierDirectoryInfo').innerText(),/合成-supplierDirectory.xlsx/);
    directory.Sheets.供应商名录.B2.v=120;await upload('supplierDirectory',directory);await analyze();directoryOutput=await download();assert.equal(directoryOutput.Sheets.谈判付款.H2.v,'票到120天','替换同名名录使用新账期');
    const badDirectory=X.utils.book_new();append(badDirectory,'名录',['供应商','其他字段'],[]);
    await upload('supplierDirectory',badDirectory);
    await frame.locator('#supplierDirectoryInfo.file-error').filter({hasText:'未找到包含 供应商名称、账期'}).waitFor();
    assert(await frame.locator('#analyze').isDisabled());assert(await frame.locator('#download').isDisabled());
    await frame.locator('#removeSupplierDirectory').click();await analyze();assert.equal((await download()).Sheets.谈判付款.H2.v,'票到30天','移除名录恢复台账来源');
    await frame.locator('#supplierDirectoryFile').setInputFiles({name:'无效名录.txt',mimeType:'text/plain',buffer:Buffer.from('invalid')});
    await frame.locator('#supplierDirectoryInfo.file-error').waitFor();assert(await frame.locator('#analyze').isDisabled());assert(await frame.locator('#download').isDisabled());
    await frame.locator('#removeSupplierDirectory').click();assert.equal(await frame.locator('#supplierDirectoryInfo.file-error').count(),0);

    const conflict=X.read(encode(data.ledger),{cellNF:true}),extra=row('台账否命中谈判表',999,'是','','2026-12-25',{'付款主体':'另一主体','账期':60});
    X.utils.sheet_add_aoa(conflict.Sheets['对账明细-李奇'],[LH.map(h=>extra[h]??'')],{origin:-1});
    await upload('ledger',conflict);await analyze();
    const termIssue=frame.locator('[data-issue-id^="payment-terms:"]');assert.equal(await termIssue.count(),1);assert(await frame.locator('#download').isDisabled());
    assert.deepEqual(await termIssue.locator('select option').allTextContents(),['请选择核对结果','保留原账期','60天','30天']);
    assert.match(await termIssue.innerText(),/票到60天：合成-ledger.xlsx \/ 对账明细-李奇 第 8 行/);
    const selected=await termIssue.locator('select option').evaluateAll(options=>options.find(o=>o.textContent==='60天').value);
    await termIssue.locator('select').selectOption(selected);
    const chosen=await download();assert.equal(chosen.Sheets.谈判付款.H2.v,'票到60天');assert.equal(await frame.locator('#negotiatedPreview tbody tr').first().locator('td').nth(7).innerText(),'票到60天');
    const reuploaded=X.utils.book_new();X.utils.book_append_sheet(reuploaded,chosen.Sheets.谈判付款,'谈判付款');
    await upload('negotiated',reuploaded);await upload('ledger',data.ledger);await analyze();
    assert.equal((await download()).Sheets.谈判付款.H2.v,'票到30天','重上传时重新按当前台账账期填充');
    await upload('negotiated',data.negotiated);

    const bad=X.read(encode(data.ledger),{cellNF:true});
    bad.Sheets['对账明细-李奇'].P2={t:'s',v:'待定'};
    bad.Sheets['对账明细-李奇'].P3={t:'e',v:23,w:'#REF!'};
    delete bad.Sheets['对账明细-孙立柱'].P1;
    await upload('ledger',bad);await analyze();
    await frame.locator('[data-issue-id^="classification:"]').first().waitFor();
    assert(await frame.locator('#download').isDisabled());
    const badNames=await frame.locator('#normalPreview tbody tr td:nth-child('+(col('供应商全称')+1)+')').allTextContents();
    for(const name of ['空OA唯一候选','空白分类多候选','别名表头本行日期'])assert(!badNames.includes(name),'异常/缺列不能按空白纳入');
    assert.equal(await frame.locator('[data-issue-id^="classification-header:"]').count(),1);
    const corrected=X.read(encode(data.ledger),{cellNF:true});
    const xu=corrected.Sheets['对账明细-徐英'];delete xu.W1;X.utils.sheet_add_aoa(xu,[['账期'],[30],[0]],{origin:'X1'});
    corrected.Sheets['对账明细-李奇'].I2={t:'s',v:'2026-12-01'};
    const dateIssue=frame.locator('[data-issue-id^="normal-payment-date:"]').filter({hasText:'零额缺日期'}),dateInput=dateIssue.locator('input[type=date]');
    const noAmount=X.read(encode(corrected),{cellNF:true}),noAmountSheet=noAmount.Sheets['对账明细-徐英'];
    noAmountSheet.A1={t:'s',v:'所属月份'};noAmountSheet.A3={t:'n',v:46327,z:'yyyy"年"m"月";@'};
    noAmountSheet.G3={t:'s',v:'2026.10-11月货款'};delete noAmountSheet.H3;noAmountSheet.X3={t:'s',v:'票到30天'};
    await upload('ledger',noAmount);await analyze();
    assert(await dateIssue.getByText('台账所属月份：2026年11月',{exact:true}).isVisible());
    assert.match(await dateIssue.innerText(),/参考付款日期：2026年12月10日/);
    assert.match(await dateIssue.innerText(),/申请付款金额缺失或无效/);
    assert.equal(await dateInput.inputValue(),'');assert(await frame.locator('#download').isDisabled());
    await upload('ledger',corrected);await analyze();
    assert.equal(await dateIssue.count(),1);assert(await frame.locator('#download').isDisabled());assert.equal(await dateIssue.locator('select').count(),0);
    assert.match(await dateIssue.innerText(),/参考付款日期：2026年11月10日/);assert.match(await dateIssue.innerText(),/2026年11月10日＋账期0天估算/);
    assert.equal(await dateInput.inputValue(),'','参考日期只提醒，不自动填写或确认');
    await dateInput.fill('2026-12-15');assert(await frame.locator('#download').isDisabled(),'填写但未确认不能下载');
    await dateIssue.getByRole('button',{name:'确认付款日期'}).click();
    const refreshed=await download(),latest=normalRecords(refreshed.Sheets.正常付款);
    assert.equal(latest.length,9);assert.equal(latest.find(row=>row.供应商全称==='空OA唯一候选').应付时间,'2026年12月1日','替换台账采用最新本行日期');
    assert.equal(latest.find(row=>row.供应商全称==='零额缺日期').预估时间,'2026年12月15日','没有预估列也必须手工填写，不能按账期自动放行');
    assert.equal(latest.find(row=>row.供应商全称==='零额缺日期')['申请付款的日期'],'2026/12/07周','人工日期同步生成申请周');
    await frame.locator('#onlyPending').uncheck();await dateInput.fill('');
    assert(await frame.locator('#download').isDisabled());assert.equal(await frame.locator('#pendingCount').innerText(),'1');
    await dateIssue.getByRole('button',{name:'确认付款日期'}).click();assert(await frame.locator('#download').isDisabled());
    await dateInput.fill('2026-12-28');await dateIssue.getByRole('button',{name:'确认付款日期'}).click();
    const amended=normalRecords((await download()).Sheets.正常付款).find(row=>row.供应商全称==='零额缺日期');
    assert.equal(amended.预估时间,'2026年12月28日');assert.equal(amended['申请付款的日期'],'2026/12/14周');
    await upload('ledger',corrected);await analyze();assert(await frame.locator('#download').isDisabled());assert.equal(await dateInput.inputValue(),'','重复上传不能套用上次人工日期');
    assert.match(await dateIssue.innerText(),/上次确认的付款日期：2026-12-28；确认时间：\d{4}-\d{2}-\d{2}/);
    await dateIssue.getByRole('button',{name:'沿用上次付款日期'}).click();
    assert.equal(normalRecords((await download()).Sheets.正常付款).find(row=>row.供应商全称==='零额缺日期').预估时间,'2026年12月28日');
    await page.reload({waitUntil:'networkidle'});
    for(const role of ['ledger','applications','oa','negotiated'])await upload(role,role==='ledger'?corrected:data[role]);
    await analyze();assert(await frame.locator('#download').isDisabled());
    assert.match(await dateIssue.innerText(),/上次确认的付款日期：2026-12-28/);
    assert(await dateIssue.getByText('台账所属月份：2026年11月',{exact:true}).isVisible());
    if(process.env.QA_SCREENSHOT)await dateIssue.screenshot({path:process.env.QA_SCREENSHOT});
    await dateIssue.getByRole('button',{name:'重新填写',exact:true}).click();
    assert.equal(await dateInput.inputValue(),'');assert(await frame.locator('#download').isDisabled());
    await dateInput.fill('2027-01-10');await dateIssue.getByRole('button',{name:'确认付款日期'}).click();await download();
    for(const [address,value] of [['A3','2026-12-01'],['B3','其他零额供应商'],['H3',0.01]]){
      const changed=X.read(encode(corrected),{cellNF:true});changed.Sheets['对账明细-徐英'][address]={t:typeof value==='number'?'n':'s',v:value};
      await upload('ledger',changed);await analyze();
      assert.equal(await frame.locator('[data-issue-id^="normal-payment-date:"] button').filter({hasText:'沿用上次付款日期'}).count(),0,'供应商、金额、所属月份任一变化都不复用');
    }
    await upload('ledger',corrected);await analyze();assert.match(await dateIssue.innerText(),/上次确认的付款日期：2027-01-10/);
    await frame.locator('body').evaluate(()=>{const write=Storage.prototype.setItem;Storage.prototype.setItem=function(k,v){if(k==='gylsjqx-funds-payment-date-history-v1')throw new DOMException('Storage full','QuotaExceededError');return write.call(this,k,v);};});
    await dateInput.fill('2027-01-15');await dateIssue.getByRole('button',{name:'确认付款日期'}).click();await download();
    assert.match(await frame.locator('#dateHistoryStatus').innerText(),/未能保存历史/);
    await page.evaluate(()=>localStorage.setItem('gylsjqx-funds-payment-date-history-v1','broken json'));
    await page.reload({waitUntil:'networkidle'});
    for(const role of ['ledger','applications','oa','negotiated'])await upload(role,role==='ledger'?corrected:data[role]);
    await analyze();assert(await frame.locator('#download').isDisabled());assert.equal(await dateIssue.getByRole('button',{name:'沿用上次付款日期'}).count(),0);
    assert.match(await frame.locator('#dateHistoryStatus').innerText(),/未能读取付款日期历史/);
    await dateInput.fill('2027-01-20');await dateIssue.getByRole('button',{name:'确认付款日期'}).click();await download();
    const months=X.read(encode(data.ledger),{cellNF:true}),li=months.Sheets['对账明细-李奇'];
    for(const row of [2,6,7])li['I'+row]={t:'s',v:''};
    li.W2={t:'s',v:'2026年11月'};li.W7={t:'s',v:'2026-11'};
    li.W6={t:'n',v:46371,f:'DATE(2026,12,15)',z:'yyyy"年"m"月"'};
    await upload('ledger',months);await analyze();
    const monthly=await download(),monthlySheet=monthly.Sheets.正常付款,monthlyRows=normalRecords(monthlySheet);
    assert.deepEqual(monthlyRows.map(row=>row.供应商全称),['空白分类多候选','有OA已结清','空OA唯一候选','调整后同申请周','台账空申请分类谈判','别名表头本行日期','月底先录入','零额缺日期','台账否命中谈判表'],'按预估月份25日计算出的申请日期参与稳定排序');
    for(const [name,month,week] of [['空OA唯一候选','2026年11月','2026/11/16周'],['调整后同申请周','2026年11月','2026/11/16周'],['月底先录入','2026年12月','2026/12/14周']]){
      const record=monthlyRows.find(row=>row.供应商全称===name);
      assert.equal(record.应付时间,'');assert.equal(record.预估时间,month);assert.equal(record['申请付款的日期'],week);
      assertNativeDate(monthlySheet,name,'预估时间',undefined,'yyyy"年"m"月"');
      assertNativeDate(monthlySheet,name,'申请付款的日期',week.slice(0,-1).replaceAll('/','-'),'yyyy/mm/dd"周"');
    }
    const monthPreview=await frame.locator('#normalPreview tbody tr').evaluateAll(nodes=>nodes.map(row=>[...row.cells].map(cell=>cell.textContent)));
    assert.deepEqual(monthPreview.map(row=>row[col('供应商全称')]),monthlyRows.map(row=>row.供应商全称));
    for(const record of monthlyRows){const shown=monthPreview.find(row=>row[col('供应商全称')]===record.供应商全称);for(const key of ['应付时间','预估时间','申请付款的日期'])assert.equal(shown[col(key)],record[key]);}
    assert.equal(await frame.locator('#pendingCount').innerText(),'0');
    const concrete=X.read(encode(months),{cellNF:true}),concreteLi=concrete.Sheets['对账明细-李奇'];
    concreteLi.W2={t:'s',v:'2026-11-30'};concreteLi.W7={t:'s',v:'2026-11-18'};concreteLi.W6={t:'s',v:'2026-12-31'};
    await upload('ledger',concrete);await analyze();
    const dated=await download(),datedSheet=dated.Sheets.正常付款,datedRows=normalRecords(datedSheet);
    assert.deepEqual(datedRows.map(row=>row.供应商全称),['空白分类多候选','调整后同申请周','有OA已结清','空OA唯一候选','台账空申请分类谈判','别名表头本行日期','月底先录入','零额缺日期','台账否命中谈判表']);
    for(const [name,estimate,week] of [['空OA唯一候选','2026年11月30日','2026/11/16周'],['调整后同申请周','2026年11月18日','2026/11/09周'],['月底先录入','2026年12月31日','2026/12/14周'],['零额缺日期','2027年1月1日','2026/12/21周']]){
      const record=datedRows.find(row=>row.供应商全称===name);assert.equal(record.应付时间,'');assert.equal(record.预估时间,estimate);assert.equal(record['申请付款的日期'],week);
    }
    const datedPreview=await frame.locator('#normalPreview tbody tr').evaluateAll(nodes=>nodes.map(row=>[...row.cells].map(cell=>cell.textContent)));
    assert.deepEqual(datedPreview.map(row=>row[col('供应商全称')]),datedRows.map(row=>row.供应商全称));
    for(const [r,record] of datedRows.entries()){
      const excelRow=r+2;
      for(const key of ['应付时间','预估时间','申请付款的日期'])assert.equal(datedPreview[r][col(key)],record[key]);
      assert.equal(record['本次申请付款金额'],originalAmounts[record.供应商全称]);
      assert.equal(datedSheet[X.utils.encode_cell({r:excelRow-1,c:col('剩余金额')})].f,record.对接人==='李奇'?undefined:`${X.utils.encode_col(col('本次申请付款金额'))}${excelRow}-${X.utils.encode_col(col('已付金额'))}${excelRow}`);
      if(record.供应商全称==='空OA唯一候选')assert.equal(datedSheet['A'+excelRow].s.fgColor.rgb,'FF0000','预估日期排序后标红跟随原记录');
    }
    assert.equal(concreteLi.W2.v,'2026-11-30','原预估日期不改写');assert.equal(await frame.locator('#pendingCount').innerText(),'0');

    const multipleApplications=X.read(encode(data.applications),{cellNF:true});
    const repeated=X.utils.sheet_to_json(multipleApplications.Sheets.付款申请汇总,{header:1,raw:true})[1].slice();repeated[0]='2026-10-15';
    X.utils.sheet_add_aoa(multipleApplications.Sheets.付款申请汇总,[repeated],{origin:-1});
    await upload('ledger',data.ledger);await upload('applications',multipleApplications);await analyze();
    const multi=await download(),multiSheet=multi.Sheets.正常付款,multiGrid=normalGrid(multiSheet),multiRecord=normalRecords(multiSheet).find(row=>row.供应商全称==='空OA唯一候选');
    assert.equal(multiRecord.申请日期,'2026年10月10日；2026年10月15日');
    assert.equal(multiRecord.提交时间汇总,'2026-10-10-100.00\n2026-10-15-100.00');
    for(const key of ['申请日期','提交时间汇总'])assert.equal(normalCell(multiSheet,'空OA唯一候选',key).t,'s','多日期摘要保留文本，不能转成单个日期');
    const unchanged=grid=>grid.slice(1).map(row=>row.filter((_,index)=>!['申请日期','提交时间汇总'].includes(headers[index])));
    assert.deepEqual(unchanged(multiGrid),unchanged(grid),'只更新申请日期摘要，原字段、记录顺序和金额不变');
    for(const name of expectedOrder)for(const key of ['本次申请付款金额','开票金额','合同总金额','已付金额','剩余金额'])assert.equal(normalCell(multiSheet,name,key).t,'n','金额字段保留数值');
    for(const key of headers)assert.equal(normalCell(multiSheet,'空OA唯一候选',key).s.fgColor.rgb,'FF0000','整行标红包括日期字段');
    const multiPreview=await frame.locator('#normalPreview tbody tr').evaluateAll(nodes=>nodes.map(row=>[...row.cells].map(cell=>cell.textContent)));
    const shownMulti=multiPreview.find(row=>row[col('供应商全称')]==='空OA唯一候选');
    for(const key of ['申请日期','提交时间汇总'])assert.equal(shownMulti[col(key)],multiRecord[key]);

    const normalApplications=X.utils.book_new();
    X.utils.book_append_sheet(normalApplications,X.utils.aoa_to_sheet([
      [...AH,'核对说明','是否已付款','应付时间'],
      ['2026-11-26','有OA已结清','合成主体',flowCode(102),90,'正常付款-正常对账表','重新申请','是','2026-12-05'],
      ['2026-12-21','有OA已结清','合成主体',flowCode(102),102,'正常付款-正常对账表','',{t:'n',v:46379,z:'yyyy-mm-dd'},'2026-12-25'],
      ['2026-12-21','空OA唯一候选','合成主体',flowCode(100),100,'正常付款','','','2026-12-25']
    ]),'付款申请汇总');
    await upload('applications',normalApplications);await analyze();
    const paidSheet=(await download()).Sheets.付款进度整理;
    const statusCells=frame.locator('#progressPreview tbody tr td:last-child');
    const expectedStates=['重新申请','已付款','未付款'];
    assert.deepEqual(await statusCells.allTextContents(),expectedStates);
    assert.match(await statusCells.nth(1).getAttribute('title'),/2026年12月23日/);
    assert.equal(await statusCells.nth(1).evaluate(c=>getComputedStyle(c).backgroundColor),'rgb(255, 0, 0)');
    assert.equal(paidSheet['!autofilter'].ref,'A1:M4');
    assert.equal(paidSheet.G3.v,102);assert.equal(paidSheet.G3.z,'0.00');
    for(const [i,state] of expectedStates.entries()){
      const r=i+2;
      assert.equal(paidSheet['K'+r].v,'未归档','保留实际 OA 流程状态');
      assert.equal(paidSheet['M'+r].v,state);
      assert.equal(paidSheet['M'+r].s?.fgColor?.rgb==='FF0000',state==='已付款');
    }

    const usd=fixture(),source=usd.ledger.Sheets['对账明细-徐英'];
    source.H2={t:'n',v:107748.07,z:'\\$#,##0.00;[Red]\\$\\-#,##0.00'};
    source.M2={t:'n',v:10000};source.N2.v='否';source.O2.v=97748.07;
    usd.oa.Sheets.Sheet0.C5.v=107748.07;
    X.utils.sheet_add_aoa(usd.oa.Sheets.Sheet0,[['币种'],[],[],[],['美元']],{origin:'H1'});
    X.utils.sheet_add_aoa(usd.applications.Sheets.付款申请汇总,[['2026-11-02','有OA已结清','合成主体',flowCode(102),107748.07,'正常付款']],{origin:-1});
    for(const role of ['ledger','applications','oa','negotiated'])await upload(role,usd[role]);
    await analyze();
    const saved=await download(),usdSheet=saved.Sheets.正常付款;
    assert.match(await frame.locator('#usdNotice').innerText(),/美元.*正常付款 1 条/);
    const shownUsd=await frame.locator('#normalPreview tbody tr').filter({hasText:'有OA已结清'}).locator('td').allTextContents();
    for(const [key,amount] of [['本次申请付款金额',107748.07],['已付金额',10000],['剩余金额',97748.07]]){
      const c=normalCell(usdSheet,'有OA已结清',key);
      assert.equal(c.t,'n');assert.equal(c.v,amount);assert.equal(c.w,'$'+amount.toFixed(2));
      assert.equal(shownUsd[col(key)],c.w);assert.equal(c.s.fgColor.rgb,'FF0000');
    }
    assert.match(normalCell(usdSheet,'有OA已结清','剩余金额').f,/^E\d+-O\d+$/);
    assert.equal(normalCell(usdSheet,'空OA唯一候选','本次申请付款金额').w,'100.00');
    assert.equal(saved.Sheets.付款进度整理.G4.w,'$107748.07');
    assert.match(await frame.locator('#progressPreview').innerText(),/\$107748\.07/);
    if(process.env.QA_USD_SCREENSHOT)await frame.locator('#normalPreview tr').filter({hasText:'有OA已结清'}).locator('td').nth(col('本次申请付款金额')).screenshot({path:process.env.QA_USD_SCREENSHOT});
    assert.deepEqual(errors,[]);
    console.log(JSON.stringify({status:'PASS',base,normalRows:9,nativeExcelDates:true,multipleDateText:true,manualDateRequired:true,clearingBlocksDownload:true,reuploadClearsManualDate:true,classification:'merged 是 applies to every source row before filtering; 否/blank included',emptyOA:'fixed 未提交OA and five blank flow fields even with candidates',due:'normal due day capped at 25; month-only, exact and manually confirmed estimates use day 25 cap for previous-week application date and stable sort; native Excel dates retain preview display; source/negotiated/progress due unchanged',financial:'李奇合同口径原值保留/no false overpayment; others zero/settled/formulas/highlights',invalidClassification:'error/value/missing column excluded with review'}));
  } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
