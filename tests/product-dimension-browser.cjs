const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const root = path.resolve(__dirname,'..'), base = new URL(process.env.QA_URL || 'https://product-dimension.test/');
const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const headers = ['物料编码','领星SKU','SKU','金蝶名称','金蝶创建时间','物料分组','销售产品线','销售系列','销售产品分类','财务加权平均价','不含税结算价','结算价','场景分组','一级品类','二级分类','三级分类','型号','品牌','国家','销售区域','当前日期','上架时间（月）','生命周期','是否正常备货'];
const materialHeaders = ['创建组织','使用组织','编码','领星SKU','SKU','名称','数据状态','禁用状态','物料属性','已使用','物料分组','创建人','创建日期','备案产品型号','UPC'];
const required = ['销售产品线','销售系列','销售产品分类','场景分组','一级品类','二级分类','三级分类','型号','当前日期','上架时间（月）','生命周期'];
const editableRequired = required.slice(0,8), computed = required.slice(8);
const optionalClassFields = ['三级分类','国家','销售区域'];
const manual = {'销售产品线':'测试产品线','销售系列':'测试系列','销售产品分类':'全新品','场景分组':'测试场景','一级品类':'测试一级','二级分类':'测试二级','三级分类':'测试三级','型号':'TEST-1','销售区域':'中国'};
const originalRow = ['OLD',0,'保留SKU','原商品名称','2024/11/30','原分组','人工分类','','',0];
function historyRow(code,sku,model,returned=false) {
  return [code,sku,sku,(returned?'退回':'正常')+'轮椅国内','2025/01/01','轮椅组','轮椅产品线','测试1系列',returned?'全新换包装-九大产品线':'全新品',10,20,30,'九大产品线','轮椅','手动轮椅',returned?'二手商品':'低靠背',model,'测试品牌','中国','中国',46000,'21个月','稳定期','是'];
}
function conflictHistory(code,line) {
  const row=historyRow(code,'000SKU','CLASH');row[1]=0;row[5]='其他历史组';row[6]=line;row[7]='冲突系列';row[9]=row[10]=row[11]='';return row;
}
const dimensionRows = [originalRow,originalRow,['1','','','短编码'],[0,'','','零编码'],['C','','','冲突旧名称'],['C','','','冲突新名称','','','人工选择分类'],
  historyRow('BASE1','M-BASE1','MD-BASE1'),historyRow('RET1','RE-M-BASE1','RE-MD-BASE1',true),historyRow('BASE2','M-BASE2','MD-BASE2'),historyRow('RET2','RE-M-BASE2','RE-MD-BASE2',true),historyRow('BASE3','M-BASE3','MD-BASE3'),conflictHistory('CLASH1','冲突甲线'),conflictHistory('CLASH2','冲突乙线')];
const oldFill=historyRow('OLD-FILL','M-BASE1','MD-BASE1');
for(const field of editableRequired)oldFill[headers.indexOf(field)]='';
oldFill[6]='轮椅产品线';oldFill[9]=0;
dimensionRows.push(oldFill);
function dimensionFixture(rows=dimensionRows) {
  const book = X.utils.book_new(), sheet = X.utils.aoa_to_sheet([headers,...rows]);
  if(sheet.E2)sheet.E2.z='m/d/yy'; if(sheet.E3)sheet.E3.z='m/d/yy';
  sheet.U2={t:'n',f:'10+32',v:42};sheet.U3={t:'n',f:'10+32',v:42};
  sheet['!autofilter']={ref:`A1:X${rows.length+1}`}; sheet['!rows']=[{}, {hidden:true}];
  X.utils.book_append_sheet(book,sheet,'Dim-YL医疗器械商品分类');
  const other = X.utils.aoa_to_sheet([['销售系列','结算价'],['人工辅助',12]]);
  other.C2={t:'n',f:'B2*2',v:24,c:[{a:'测试',t:'原辅助表批注'}]}; other['!ref']='A1:C2';
  X.utils.book_append_sheet(book,other,'Sheet1');
  return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
function materialRow(code,name,organization='集团',sku=0,group='新分组',created='2026/11/14') {
  return ['集团',organization,code,sku,sku===0?'000SKU':sku,name,'已审核','否','自制','是',group,'测试',created,'不可自动映射型号',''];
}
const materialRows = [materialRow('OLD','物料表不要覆盖旧名称'),materialRow('0001','带前导零新增','集团','M-BASE1','轮椅组'),materialRow('0001','带前导零新增','子公司','M-BASE1','轮椅组'),materialRow('RETURN','第三款退回轮椅国内','集团','RE-M-BASE3','轮椅组'),materialRow('NEW','<img src=x onerror=alert(1)> & 新商品','集团',0,'轮椅组'),materialRow(0,'不要覆盖零编码')];
function materialFixture(rows=materialRows) {
  const book=X.utils.book_new(); X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([materialHeaders,...rows]),'Sheet1');
  return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
async function materialFormulaFixture(cacheXml) {
  const zip=await Zip.loadAsync(materialFixture([materialRow('FORMULA','待替换公式')])),name='xl/worksheets/sheet1.xml';
  const xml=await zip.file(name).async('string');
  const next=xml.replace(/<c\b[^>]*\br="F2"[^>]*>[\s\S]*?<\/c>/,'<c r="F2" t="str"><f>IF(1=1,&quot;&quot;,&quot;名称&quot;)</f>'+cacheXml+'</c>');
  assert.notEqual(next,xml,'合成缺缓存公式已写入物料名称 F2');zip.file(name,next);
  return zip.generateAsync({type:'nodebuffer'});
}
async function upload(scope,slot,buffer,name) {
  await scope.locator(`#${slot}File:not([disabled])`).setInputFiles({name,mimeType:mime,buffer});
  await scope.locator(`#${slot}File:not([disabled])`).waitFor({timeout:120000});
}
async function ready(scope,label='') {
  try{await scope.locator('#download:not([disabled])').waitFor({timeout:20000});}
  catch(error){throw Error(`${label} 下载未启用：${await scope.locator('#status').textContent()}；${await scope.locator('#pending-counts').textContent()}；${JSON.stringify(await scope.locator('#reviews input[aria-invalid="true"]').evaluateAll(inputs=>inputs.map(input=>({code:input.dataset.code,field:input.dataset.field,value:input.value,note:document.getElementById(input.getAttribute('aria-describedby'))?.textContent}))))}`,{cause:error});}
}
async function confirmRemaining(scope) {
  const filter=await scope.locator('#review-filter').inputValue(),search=await scope.locator('#review-search').inputValue();
  await scope.locator('#review-search').fill('');await scope.locator('#review-filter').selectOption('pending');
  let confirmed=0;
  while(await scope.locator('#reviews .confirm-review').count()) {
    const button=scope.locator('#reviews .confirm-review').first(),card=button.locator('xpath=ancestor::tr[1]');
    assert(await button.isEnabled(),'异常内容不能通过确认跳过：'+await card.innerText());
    await button.click();
    assert(++confirmed<25000,'逐行人工确认必须有进展');
  }
  await scope.locator('#review-filter').selectOption(filter);await scope.locator('#review-search').fill(search);
}
async function confirmedReady(scope,label='') {
  await confirmRemaining(scope);await ready(scope,label);
}
function field(scope,code,name) { return scope.locator(`#reviews input[data-code=${JSON.stringify(code)}][data-field=${JSON.stringify(name)}]`); }
async function setField(scope,code,name,value) {
  const input=field(scope,code,name);await input.fill(value);await input.dispatchEvent('change');
}
async function allReviews(scope) { await scope.locator('#review-filter').selectOption('all'); }
async function fillRequired(scope,code,values=manual) {
  await allReviews(scope);for(const name of editableRequired)await setField(scope,code,name,values[name]);
}
async function productRows(scope,code) {
  const filter=await scope.locator('#review-filter').inputValue(),search=await scope.locator('#review-search').inputValue();
  await scope.locator('#review-filter').selectOption('all');await scope.locator('#review-search').fill(code);
  const rows=await scope.locator('#reviews tbody tr').evaluateAll((rows,key)=>rows.map(row=>Array.from(row.cells).slice(0,24).map(cell=>cell.querySelector('input')?.value??cell.querySelector('output')?.textContent??cell.textContent)).filter(values=>values[0]===key),code);
  await scope.locator('#review-filter').selectOption(filter);await scope.locator('#review-search').fill(search);
  return rows;
}
async function productRow(scope,code) {return (await productRows(scope,code))[0];}
async function download(page,scope) {
  const expectedName=await scope.locator('#dimensionFile').evaluate(input=>input.files[0].name);
  const pending=page.waitForEvent('download',{timeout:120000}); await scope.locator('#download').click();
  const file=await pending, chunks=[];
  for await(const chunk of await file.createReadStream())chunks.push(chunk);
  assert.equal(file.suggestedFilename(),expectedName,'下载名称必须与本次商品维度表上传名称完全一致');
  return Buffer.concat(chunks);
}
async function preserved(before,after) {
  const a=await Zip.loadAsync(before),b=await Zip.loadAsync(after);
  // Auxiliary worksheets and their comments/drawings must remain byte-identical.
  const pending=['xl/worksheets/sheet2.xml'],seen=new Set();
  while(pending.length){
    const name=pending.pop();if(seen.has(name))continue;seen.add(name);
    assert(a.file(name),name);assert(b.file(name),name);
    assert.equal(await b.file(name).async('base64'),await a.file(name).async('base64'),name+' must stay unchanged');
    const rels=path.posix.join(path.posix.dirname(name),'_rels',path.posix.basename(name)+'.rels');
    if(!a.file(rels))continue;
    assert(b.file(rels),rels);const xml=await a.file(rels).async('string');
    assert.equal(await b.file(rels).async('string'),xml,rels+' must stay unchanged');
    for(const match of xml.matchAll(/<Relationship\b[^>]*\/?\s*>/g)){
      if(/\bTargetMode="External"/.test(match[0]))continue;
      const target=/\bTarget="([^"]+)"/.exec(match[0])?.[1];if(!target)continue;
      const decoded=target.replace(/&amp;/g,'&').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&lt;/g,'<').replace(/&gt;/g,'>');
      pending.push(decoded.startsWith('/')?decoded.slice(1):path.posix.normalize(path.posix.join(path.posix.dirname(name),decoded)));
    }
  }
}
function assertOutput(bytes) {
  const book=X.read(bytes,{type:'buffer',cellNF:true,cellStyles:true,cellFormula:true}),sheet=book.Sheets['Dim-YL医疗器械商品分类'];
  assert.deepEqual(book.SheetNames,['Dim-YL医疗器械商品分类','Sheet1']);
  const expected=[...dimensionRows.map(row=>String(row[0])),'0001','RETURN','NEW'];
  assert.equal(sheet['!ref'],`A1:X${expected.length+1}`);
  const codes=expected.map((_,index)=>String(sheet['A'+(index+2)].v));
  assert.deepEqual(codes,expected,'原记录含重复编码保序，新增编码追加');
  const rows=new Map(codes.map((code,index)=>[code,index+2]));
  const original=X.read(dimensionFixture(),{type:'buffer',cellNF:true}).Sheets['Dim-YL医疗器械商品分类'];
  dimensionRows.forEach((values,index)=>{
    for(let c=1;c<24;c++) {
      if(computed.includes(headers[c]))continue;
      const address=X.utils.encode_col(c)+(index+2),prior=original[address]?.v??'';
      if(prior!=='')assert.equal(sheet[address]?.v??'',prior,`${address} 原有 ${headers[c]} 不覆盖`);
    }
  });
  for(let r=2;r<=expected.length+1;r++) {
    assert.equal(sheet['U'+r].f,'TODAY()');assert.equal(sheet['U'+r].v,46340);
    assert(sheet['V'+r].f,`V${r} 月龄为公式`);assert(sheet['W'+r].f,`W${r} 生命周期为公式`);
  }
  const get=(code,name)=>sheet[X.utils.encode_col(headers.indexOf(name))+rows.get(code)];
  assert.equal(get('OLD','金蝶创建时间').v,'2024/11/30','旧创建日期原文不改');
  assert.equal(get('OLD','财务加权平均价').v,0,'零值不改');
  assert.equal(get('OLD-FILL','销售系列').v,'测试1系列');assert.equal(get('OLD-FILL','型号').v,'MD-BASE1');
  assert.equal(get('0001','物料编码').t,'s');assert.equal(get('0001','领星SKU').v,'M-BASE1');assert.equal(get('0001','SKU').v,'M-BASE1');assert.equal(get('0001','金蝶名称').v,'带前导零新增');
  assert.equal(get('0001','上架时间（月）').v,'0个月');assert.equal(get('0001','生命周期').v,'新品期');
  assert.equal(get('0001','销售产品线').v,'轮椅产品线');assert.equal(get('0001','销售系列').v,'测试1系列');assert.equal(get('0001','销售产品分类').v,'全新品');
  assert.equal(get('RETURN','销售产品分类').v,'全新换包装-九大产品线');assert.equal(get('RETURN','三级分类').v,'二手商品');assert.equal(get('RETURN','型号').v,'MD-BASE3');
  assert.equal(get('NEW','领星SKU').v,'0');assert.equal(get('NEW','SKU').v,'000SKU');assert.equal(get('NEW','销售系列').v,'手工指定系列');assert.equal(get('NEW','金蝶名称').v,'<img src=x onerror=alert(1)> & 新商品');
  for(const code of ['0001','RETURN','NEW'])for(const name of editableRequired){const cell=get(code,name);assert(cell&&cell.v!==''&&!/待确认|待补充|未知|^\/$/.test(String(cell.v)),code+' 必填 '+name);assert.equal(cell.f,undefined);}
  for(const code of ['0001','NEW'])for(const name of ['财务加权平均价','不含税结算价','结算价'])assert([undefined,null,''].includes(get(code,name)?.v),'新编码不继承历史价格');
  assert.equal(sheet['!autofilter'].ref,`A1:X${expected.length+1}`);assert(!(sheet['!rows']||[]).some(r=>r?.hidden),'所有记录可见');
  return book;
}
(async()=>{
  if((process.env.QA_DIMENSION_FILE||process.env.QA_MATERIAL_FILE)&&process.env.QA_URL&&!['localhost','127.0.0.1','[::1]'].includes(base.hostname))throw Error('真实文件仅允许本地验收');
  const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
  try{
    const context=await browser.newContext({acceptDownloads:true,viewport:{width:1440,height:1000}}),page=await context.newPage(),errors=[];
    page.setDefaultTimeout(30000);page.on('pageerror',e=>errors.push(e.message));
    await context.addInitScript(()=>{const RealDate=Date;window.Date=class extends RealDate{constructor(...args){super(...(args.length?args:['2026-11-14T04:00:00Z']));}static now(){return new RealDate('2026-11-14T04:00:00Z').getTime();}};});
    await context.addInitScript(()=>localStorage.setItem('gylsjqx-product-dimension-version','9999'));
    await context.route('**/*',route=>{
      const req=route.request(),url=new URL(req.url());
      if(url.origin!==base.origin||!['GET','HEAD'].includes(req.method()))return route.abort();
      if(process.env.QA_URL)return route.continue();
      const relative=decodeURIComponent(url.pathname).slice(1)||'index.html';if(relative.split('/').includes('..'))return route.abort();
      const file=path.join(root,relative);if(!fs.existsSync(file)||!fs.statSync(file).isFile())return route.fulfill({status:404,body:''});
      return route.fulfill({contentType:file.endsWith('.html')?'text/html; charset=utf-8':file.endsWith('.css')?'text/css':'application/javascript',body:fs.readFileSync(file)});
    });
    await page.goto(new URL('product-dimension.html',base).href,{waitUntil:'networkidle'});
    assert.equal(await page.locator('h1').innerText(),'维护商品维度表');assert(await page.locator('#download').isDisabled());
    await upload(page,'dimension',dimensionFixture([historyRow('BASE','BASE','旧型号')]),'型号测试.xlsx');
    await upload(page,'material',materialFixture([
      materialRow('CASE-L','D55标准锂电版6AH银色老年代步车（中国夕阳岁月）','集团','D55-SV-L-6AH-XYSY','产品/电动代步车/电动代步车'),
      materialRow('CASE-P','D55标准铅酸版9AH红色老年代步车（美国）','集团','D55-RD-P-9AH-A','产品/电动代步车/电动代步车'),
      materialRow('CASE-KIT','E61水泵冲洗套装','集团','E61-PJ-SBCXTZ','产品/其它非医疗类/其它类')
    ]),'型号物料.xlsx');
    await ready(page,'已确认型号无需再次人工确认');
    assert.equal((await productRow(page,'CASE-L'))[16],'D55-SV-L-6AH');
    const variants=X.read(await download(page,page),{cellNF:true}).Sheets['Dim-YL医疗器械商品分类'];
    assert.equal(variants.Q3.t,'s');assert.equal(variants.Q3.v,'D55-SV-L-6AH');assert.equal(variants.Q4.v,'D55-RD-P-9AH');
    assert.equal(variants.O5.v,'护理床配件');assert.equal(variants.P5.v,'护理床配件');
    await page.locator('#clear').click();
    const hierarchyRow=(code,series,category,upper,lower,group='独立轮椅物料组')=>{
      const row=historyRow(code,'CAT-'+code,'MODEL-'+code);row[3]='层级测试商品'+code;row[5]=group;row[7]=series;row[8]=category;row[13]=upper;row[14]=lower;row[15]='细类'+code;return row;
    };
    const hierarchyRows=[hierarchyRow('CAT-HISTORY-A','系列甲','全新品','轮椅','手动轮椅'),hierarchyRow('CAT-HISTORY-B','系列乙','二手商品-九大产品线','轮椅','手动轮椅'),hierarchyRow('CAT-TARGET','不同系列','全新换包装-九大产品线','',''),hierarchyRow('CAT-MANUAL','人工系列','人工产品分类','人工一级','人工二级','独立人工物料组')];
    await upload(page,'dimension',dimensionFixture(hierarchyRows),'一级二级唯一规律.xlsx');await ready(page,'物料组及产品线唯一品类不受系列与商品状态差异阻挡');
    const hierarchyTarget=await productRow(page,'CAT-TARGET');assert.equal(hierarchyTarget[13],'轮椅');assert.equal(hierarchyTarget[14],'手动轮椅');assert.equal(hierarchyTarget[7],'不同系列');assert.equal(hierarchyTarget[8],'全新换包装-九大产品线');
    let hierarchyBook=X.read(await download(page,page)),hierarchySheet=hierarchyBook.Sheets[hierarchyBook.SheetNames[0]];assert.equal(hierarchySheet.N4.v,'轮椅');assert.equal(hierarchySheet.O4.v,'手动轮椅');assert.equal(hierarchySheet.N5.v,'人工一级');assert.equal(hierarchySheet.O5.v,'人工二级');
    const hierarchyConflict=[hierarchyRow('CAT-CONFLICT-A','系列甲','全新品','轮椅','手动轮椅'),hierarchyRow('CAT-CONFLICT-B','系列乙','全新品','轮椅','电动轮椅'),hierarchyRow('CAT-CONFLICT-TARGET','未维护系列','全新品','','')];
    await upload(page,'dimension',dimensionFixture(hierarchyConflict),'一级二级冲突.xlsx');assert(await page.locator('#download').isDisabled(),'二级冲突不能猜测');
    assert.equal((await productRow(page,'CAT-CONFLICT-TARGET'))[13],'轮椅');assert.equal((await productRow(page,'CAT-CONFLICT-TARGET'))[14],'');
    await upload(page,'dimension',dimensionFixture([...hierarchyConflict.slice(0,2),hierarchyRow('CAT-PARENT-CONFLICT','未维护系列','全新品','人工不同一级','')]),'品类上下级冲突.xlsx');assert(await page.locator('#download').isDisabled());assert.equal((await productRow(page,'CAT-PARENT-CONFLICT'))[13],'人工不同一级');assert.equal((await productRow(page,'CAT-PARENT-CONFLICT'))[14],'','已有一级不符时不能套用二级');
    const accessoryRows=Array.from({length:2},(_,i)=>{const row=historyRow('ACCESSORY-'+i,'ACCESSORY-SKU-'+i,'');row[3]='测试配件'+i;row[5]='配件独立组';row[6]=row[7]=row[8]='其他/配件';row[12]='其他';row[13]='配件';row[14]='售后配件';row[15]='';return row;});
    await upload(page,'dimension',dimensionFixture(accessoryRows),'配件型号留空.xlsx');await ready(page,'明确其他配件空型号无需确认');assert.equal(await page.locator('#reviews .confirm-review').count(),0);
    let accessoryBook=X.read(await download(page,page)),accessorySheet=accessoryBook.Sheets[accessoryBook.SheetNames[0]];assert.equal(accessorySheet.Q2?.v??'','');assert.equal(accessorySheet.Q3?.v??'','');
    await allReviews(page);assert.equal(await field(page,'ACCESSORY-0','型号').getAttribute('readonly'),null,'原配件空型号可自愿填写');await setField(page,'ACCESSORY-0','型号','人工配件型号');await ready(page,'配件型号手填无需额外确认');
    const accessoryEdited=await download(page,page);accessoryBook=X.read(accessoryEdited);accessorySheet=accessoryBook.Sheets[accessoryBook.SheetNames[0]];assert.equal(accessorySheet.Q2.v,'人工配件型号');assert.equal(accessorySheet.Q3?.v??'','','本轮配件手填不扩散');
    await setField(page,'ACCESSORY-0','型号','');await ready(page,'配件型号清空仍可下载');assert.equal((await productRow(page,'ACCESSORY-0'))[16],'');
    await upload(page,'dimension',accessoryEdited,'人工配件型号保留.xlsx');await ready(page,'配件已有型号保留');await allReviews(page);assert.equal((await productRow(page,'ACCESSORY-0'))[16],'人工配件型号');assert.equal(await field(page,'ACCESSORY-0','型号').locator('xpath=self::*[not(@readonly) and not(@disabled)]').count(),0);
    const nonAccessory=historyRow('NOT-ACCESSORY','NO-MODEL-CANDIDATE','');nonAccessory[3]='名称含配件但分类为整机';nonAccessory[5]='整机独立组';nonAccessory[6]='整机产品线';nonAccessory[7]='整机系列';
    await upload(page,'dimension',dimensionFixture([...accessoryRows,nonAccessory]),'非配件型号仍核对.xlsx');assert(await page.locator('#download').isDisabled(),'非配件不能仅凭名称跳过型号确认');assert.equal(await page.locator('tr.review[data-code="NOT-ACCESSORY"] .confirm-review').count(),1);
    const originalModel=historyRow('MODEL-SOURCE','M-APPROVED','MD-APPROVED'),secondHistory=historyRow('SECOND-HISTORY','K1-M-OTHER','K1-MD-OTHER'),wrapHistory=historyRow('WRAP-HISTORY','RE-M-OTHER','RE-MD-OTHER',true);
    secondHistory[3]='二手历史轮椅国内';secondHistory[8]='二手商品-九大产品线';wrapHistory[3]='全新换包装历史轮椅国内';
    const namedTargets=[['NAME-SECOND','K1-M-APPROVED','二手测试甲轮椅国内','二手商品-九大产品线'],['NAME-WRAP','RE-M-APPROVED','全新换包装测试乙轮椅国内','全新换包装-九大产品线'],['NAME-NEW-WRAP','RE-M-APPROVED','新换包装测试丙轮椅国内','全新换包装-九大产品线']];
    const namedRows=namedTargets.map(([code,sku,name])=>{const row=historyRow(code,sku,'');row[3]=name;row[8]='';return row;});
    const manuallyNamed=historyRow('NAME-PRESERVE','RE-M-APPROVED','人工型号');manuallyNamed[3]='全新换包装保留人工商品国内';manuallyNamed[8]='人工原分类';
    await upload(page,'dimension',dimensionFixture([originalModel,secondHistory,wrapHistory,...namedRows,manuallyNamed]),'名称和型号规则.xlsx');
    await ready(page,'按名称和场景自动分类，唯一型号采用候选原文');
    for(const [code,,,category] of namedTargets){const row=await productRow(page,code);assert.equal(row[8],category,'名称标记对应历史分类');assert.equal(row[16],'MD-APPROVED','唯一候选不补RE或K1前缀');}
    assert.equal((await productRow(page,'NAME-PRESERVE'))[8],'人工原分类');assert.equal((await productRow(page,'NAME-PRESERVE'))[16],'人工型号');
    const namedBook=X.read(await download(page,page)),namedSheet=namedBook.Sheets[namedBook.SheetNames[0]];
    for(const [index,[,,,category]] of namedTargets.entries()){assert.equal(namedSheet['I'+(index+5)].v,category);assert.equal(namedSheet['Q'+(index+5)].v,'MD-APPROVED');}
    const optionalRows=Array.from({length:2},(_,i)=>{
      const row=historyRow('OPTIONAL-EMPTY'+i,'OPT-SKU-'+i,'OPT-MODEL-'+i);row[3]='合成零件'+i;row[5]='独立选填组';
      for(const name of optionalClassFields)row[headers.indexOf(name)]='';return row;
    });
    await upload(page,'dimension',dimensionFixture(optionalRows),'三列允许空白.xlsx');
    await ready(page,'只有三级分类、国家、销售区域为空，无需确认');assert.equal(await page.locator('#reviews .confirm-review').count(),0);
    let optionalBook=X.read(await download(page,page)),optionalSheet=optionalBook.Sheets[optionalBook.SheetNames[0]];
    for(const column of ['P','S','T'])for(const r of [2,3])assert.equal(optionalSheet[column+r]?.v??'','',column+r+'可选字段留空导出');
    await allReviews(page);
    const optionalManual={'三级分类':'人工三级','国家':'德国','销售区域':'欧洲'};
    for(const name of optionalClassFields){assert.equal(await field(page,'OPTIONAL-EMPTY0',name).getAttribute('readonly'),null,name+'原空白仍可手填');await setField(page,'OPTIONAL-EMPTY0',name,optionalManual[name]);}
    await ready(page,'可选字段手工填写后无需额外确认');const optionalEdited=await download(page,page);optionalBook=X.read(optionalEdited);optionalSheet=optionalBook.Sheets[optionalBook.SheetNames[0]];
    for(const name of optionalClassFields){const column=X.utils.encode_col(headers.indexOf(name));assert.equal(optionalSheet[column+'2'].v,optionalManual[name]);assert.equal(optionalSheet[column+'3']?.v??'','','本次手填不作为其他行学习样本');}
    for(const name of optionalClassFields)await setField(page,'OPTIONAL-EMPTY0',name,'');await ready(page,'可选字段再次清空直接可下载');
    optionalBook=X.read(await download(page,page));optionalSheet=optionalBook.Sheets[optionalBook.SheetNames[0]];for(const column of ['P','S','T'])assert.equal(optionalSheet[column+'2']?.v??'','');
    await upload(page,'dimension',optionalEdited,'保留人工分类.xlsx');await ready(page,'已有人工可选分类保持原值');await allReviews(page);
    for(const name of optionalClassFields){assert.equal(await field(page,'OPTIONAL-EMPTY0',name).locator('xpath=self::*[not(@readonly) and not(@disabled)]').count(),0,name+'来源非空不可覆盖');assert.equal((await productRow(page,'OPTIONAL-EMPTY0'))[headers.indexOf(name)],optionalManual[name]);}
    const requiredMissing=optionalRows.map(row=>{const copy=row.slice();copy[6]='';return copy;});
    await upload(page,'dimension',dimensionFixture(requiredMissing),'必填缺失仍核对.xlsx');assert(await page.locator('#download').isDisabled(),'其他必填空白仍需确认');assert((await page.locator('#reviews .confirm-review').count())>0);
    const original=dimensionFixture(),material=materialFixture();
    await upload(page,'dimension',original,'合成维度.xlsx');
    assert(await page.locator('#download').isDisabled(),'原有未确定字段须确认后才能下载');
    assert.deepEqual(await page.locator('#reviews thead th').allTextContents(),[...headers,'确认处理'],'核对表完整24列及行末确认');
    assert.equal(await page.locator('#reviews > details').count(),0,'不再逐商品展开卡片');
    const originals=page.locator('tr.review[data-code="OLD"]');assert.equal(await originals.count(),2,'同编码原行分别展示');
    await page.locator('#review-search').fill('保留SKU');assert.equal(await page.locator('#reviews tr.review').count(),2,'核对列表支持已有SKU搜索');await page.locator('#review-search').fill('');
    const firstKey=await originals.first().getAttribute('data-row-key'),secondKey=await originals.nth(1).getAttribute('data-row-key');assert.notEqual(firstKey,secondKey);
    const firstOld=page.locator(`tr.review[data-row-key=${JSON.stringify(firstKey)}]`);
    const contextText=await firstOld.innerText();
    for(const value of ['保留SKU','原商品名称','原分组','人工分类','合成维度.xlsx'])assert(contextText.includes(value),'核对展示原有上下文：'+value);
    assert.equal(await firstOld.locator('input[data-field="销售产品线"]:not([readonly]):not([disabled])').count(),0,'已有人工产品线不可编辑');
    const oldSeries=firstOld.locator('input[data-field="销售系列"]');assert(await oldSeries.isVisible(),'单元格直接填写，无需展开商品');await oldSeries.fill('123');await oldSeries.dispatchEvent('change');
    assert.equal(await firstOld.count(),1,'旧行无效人工分类仍在待确认列表');assert.equal(await oldSeries.getAttribute('aria-invalid'),'true');assert(await firstOld.locator('.confirm-review').isDisabled(),'无效人工分类不能确认后绕过');
    await oldSeries.fill('人工旧系列');await oldSeries.dispatchEvent('change');assert.equal(await oldSeries.getAttribute('aria-invalid'),'false');
    assert.equal((await productRow(page,'OLD'))[7],'人工旧系列','原有空白允许人工补充');
    const oldPreview=await productRows(page,'OLD');
    assert.equal(oldPreview[1][7],'','同编码第二行不继承第一行填写');
    await firstOld.locator('.confirm-review').click();
    assert.equal(await page.locator(`tr.review[data-row-key=${JSON.stringify(firstKey)}]`).count(),0,'确认后移出未确认列表');
    assert.equal(await page.locator(`tr.review[data-row-key=${JSON.stringify(secondKey)}]`).count(),1,'另一个同编码行仍须独立确认');
    await page.locator('#review-filter').selectOption('reviewed');assert.equal(await firstOld.count(),1,'可查看已确认未确定项');
    await oldSeries.fill('人工调整系列');await oldSeries.dispatchEvent('change');
    await page.locator('#review-filter').selectOption('pending');assert.equal(await firstOld.count(),1,'修改本行后原确认失效');
    await confirmedReady(page,'历史空白补填并逐行确认');
    const manuallyFilled=X.read(await download(page,page)),manuallyFilledSheet=manuallyFilled.Sheets[manuallyFilled.SheetNames[0]];
    assert.equal(manuallyFilledSheet.H2.v,'人工调整系列');assert.equal(manuallyFilledSheet.H3?.v??'','');
    await upload(page,'dimension',original,'合成维度.xlsx');assert(await page.locator('#download').isDisabled(),'重新上传不沿用旧确认');await confirmedReady(page,'只上传维度表');
    assert.equal((await productRow(page,'OLD-FILL'))[7],'测试1系列','原空白按历史自动补齐');
    assert.equal(await field(page,'OLD-FILL','销售系列').count(),0,'旧商品不要求人工选择');
    const dimensionOnly=await download(page,page);await preserved(original,dimensionOnly);
    const onlySheet=X.read(dimensionOnly,{cellFormula:true}).Sheets['Dim-YL医疗器械商品分类'];
    assert.equal(onlySheet['!ref'],`A1:X${dimensionRows.length+1}`);assert.equal(onlySheet.U2.f,'TODAY()');assert(onlySheet.V2.f);assert(onlySheet.W2.f);
    await upload(page,'material',material,'合成物料.xlsx');
    assert(await page.locator('#download').isDisabled(),'未确认字段留空时先阻止下载');
    assert.equal(await page.locator('#review-filter').inputValue(),'pending');
    assert.match(await page.locator('#pending-counts').innerText(),/[1-9]/);
    assert.equal(await page.locator('#preview').count(),0,'移除独立预览及其控件');
    assert.equal(await page.locator('#reviews th').count(),25,'完整24列与确认处理');
    assert.equal((await productRow(page,'0001'))[0],'0001');assert.equal((await productRow(page,'NEW'))[0],'NEW');assert.equal(await page.locator('#reviews img').count(),0);
    assert.equal(await field(page,'NEW','销售系列').count(),1);assert.equal(await field(page,'0001','销售系列').count(),0,'默认仅显示待补商品');
    const auto=await productRow(page,'0001'),returned=await productRow(page,'RETURN');
    assert.equal(auto[6],'轮椅产品线');assert.equal(auto[7],'测试1系列');assert.equal(auto[8],'全新品');
    assert.equal(returned[8],'全新换包装-九大产品线');assert.equal(returned[15],'二手商品');assert.equal(returned[16],'MD-BASE3');
    assert.equal((await productRow(page,'NEW'))[6],'','精确SKU冲突保留空白，不使用宽泛同组产品线');
    assert.equal(await field(page,'NEW','销售产品线').getAttribute('aria-invalid'),'false','空白不是错误');
    await confirmedReady(page,'逐行确认保留空白');
    const initial=await download(page,page),initialBook=X.read(initial),initialRows=X.utils.sheet_to_json(initialBook.Sheets[initialBook.SheetNames[0]],{header:1,defval:''});
    assert.equal(initialRows.find(row=>row[0]==='NEW')[6],'','下载不写待确认或零');await preserved(original,initial);
    await fillRequired(page,'NEW');await confirmedReady(page);
    for(const name of computed){
      assert.equal(await field(page,'0001',name).count(),0,name+'不可编辑');
      const output=page.locator(`#reviews output[data-code="0001"][data-field=${JSON.stringify(name)}]`);assert.equal(await output.count(),1);assert(await output.textContent(),name+'只读结果');
    }
    for(const name of editableRequired){
      const prior=await field(page,'0001',name).inputValue();await setField(page,'0001',name,'');if(optionalClassFields.includes(name))assert(await page.locator('#download').isEnabled(),name+'清空无需确认');else assert(await page.locator('#download').isDisabled(),name+'清空后须重新确认');
      await setField(page,'0001',name,'待确认');assert(await page.locator('#download').isDisabled(),name+'占位值阻断');
      await setField(page,'0001',name,prior);await confirmedReady(page,'恢复'+name+'='+prior);
    }
    await setField(page,'NEW','销售系列','手工指定系列');await setField(page,'NEW','金蝶创建时间','2026-11-01');await confirmedReady(page);
    assert.equal(await field(page,'NEW','销售系列').inputValue(),'手工指定系列','重算不覆盖手工值');
    assert.equal((await productRow(page,'NEW'))[7],'手工指定系列');
    await upload(page,'material',material,'替换物料.xlsx');assert(await page.locator('#download').isDisabled(),'替换物料清除旧补录及确认');
    await allReviews(page);assert.notEqual(await field(page,'NEW','销售系列').inputValue(),'手工指定系列');
    await fillRequired(page,'NEW');await setField(page,'NEW','销售系列','手工指定系列');await confirmedReady(page);
    await upload(page,'dimension',original,'合成维度.xlsx');assert(await page.locator('#download').isDisabled(),'替换维度清除旧补录及确认');
    await fillRequired(page,'NEW');await setField(page,'NEW','销售系列','手工指定系列');await confirmedReady(page);
    assert.match(await page.locator('#issues').textContent(),/C/,'重复编码内容不同仍提示来源且不丢弃');
    const bytes=await download(page,page);assertOutput(bytes);await preserved(original,bytes);
    if(process.env.QA_SCREENSHOT)await page.screenshot({path:process.env.QA_SCREENSHOT,fullPage:true});
    await page.setViewportSize({width:390,height:844});const dimensions=await page.locator('body').evaluate(body=>({width:body.clientWidth,scroll:body.scrollWidth}));assert(dimensions.scroll<=dimensions.width+2,'窄屏仅表格横向滚动');
    if(process.env.QA_MOBILE_SCREENSHOT){await page.locator('#reviews').first().evaluate(el=>el.scrollIntoView({block:'start'}));await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))));await page.screenshot({path:process.env.QA_MOBILE_SCREENSHOT});}
    await page.setViewportSize({width:1440,height:1000});
    await upload(page,'dimension',bytes,'合成维度_V1.xlsx');await confirmedReady(page);assertOutput(await download(page,page));
    assert.equal(await page.locator('#reviews .confirm-review').count(),0,'重新上传后剩余空白逐行确认完成');
    for(const slot of ['material','dimension']){
      await upload(page,slot,Buffer.from('broken'),'损坏.xlsx');assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#status').innerText(),/失败|异常|有效|格式/);
      await upload(page,slot,slot==='material'?material:bytes,slot==='material'?'合成物料.xlsx':'合成维度.xlsx');await confirmedReady(page);
    }
    await upload(page,'material',materialFixture([materialRow('','缺失编码')]),'缺编码.xlsx');assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#issues').innerText(),/编码/);
    await upload(page,'material',await materialFormulaFixture(''),'缺公式计算结果.xlsx');assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#issues').innerText(),/公式|缓存|计算结果/);assert.match(await page.locator('#issues').innerText(),/F2/);
    const aliasZip=await Zip.loadAsync(await materialFormulaFixture(''));
    aliasZip.file('xl/workbook.xml',(await aliasZip.file('xl/workbook.xml').async('string')).replace(/xmlns:r=/g,'xmlns:rel=').replace(/ r:id=/g,' rel:id='));
    await upload(page,'material',await aliasZip.generateAsync({type:'nodebuffer'}),'关系前缀不同且缺公式结果.xlsx');assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#issues').innerText(),/F2/);
    await upload(page,'material',await materialFormulaFixture('<v></v>'),'公式结果为空字符串.xlsx');assert.doesNotMatch(await page.locator('#issues').textContent(),/没有计算结果|缺少.*结果/);await fillRequired(page,'FORMULA');await confirmedReady(page);
    await upload(page,'material',materialFixture([materialRow('CONFLICT','名称甲'),materialRow('CONFLICT','名称乙')]),'冲突物料.xlsx');assert(await page.locator('#download').isDisabled());assert.match(await page.locator('#issues').innerText(),/冲突|不同/);
    await upload(page,'material',material,'合成物料.xlsx');await confirmedReady(page);
    await upload(page,'material',materialFixture([materialRow('FUTURE','未来创建国内','集团','M-BASE1','轮椅组','2026/12/01')]),'未来日期.xlsx');
    assert(await page.locator('#download').isDisabled(),'未来创建日期留空月龄，须确认原日期');assert.deepEqual((await productRow(page,'FUTURE')).slice(21,23),['','']);await allReviews(page);
    assert.match(await page.locator('#pending-counts').innerText(),/[1-9]/);await confirmedReady(page,'确认未来日期原值');await allReviews(page);await setField(page,'FUTURE','金蝶创建时间','日期不详');assert(await page.locator('#download').isDisabled(),'改变日期使确认失效');assert.deepEqual((await productRow(page,'FUTURE')).slice(21,23),['','']);
    await setField(page,'FUTURE','金蝶创建时间','');assert.equal((await productRow(page,'FUTURE'))[4],'2024-01-01');assert.deepEqual((await productRow(page,'FUTURE')).slice(21,23),['34个月','衰弱期'],'空白日期按2024/01/01计算');await confirmedReady(page);
    await setField(page,'FUTURE','金蝶创建时间','2026-04-14');await confirmedReady(page);const repaired=await productRow(page,'FUTURE');assert.equal(repaired[21],'7个月');assert.equal(repaired[22],'稳定期');
    await upload(page,'material',material,'合成物料.xlsx');await confirmedReady(page);
    await page.evaluate(()=>{window.__realDimensionExport=window.ProductDimensionExport;window.ProductDimensionExport=async()=>{throw Error('测试生成失败');};});
    await page.locator('#download').click();await page.locator('#status').filter({hasText:'测试生成失败'}).waitFor();
    await page.evaluate(()=>window.ProductDimensionExport=window.__realDimensionExport);await download(page,page);
    await page.reload({waitUntil:'networkidle'});await upload(page,'dimension',bytes,'合成维度.xlsx');await upload(page,'material',material,'合成物料.xlsx');await confirmedReady(page);await download(page,page);
    await page.locator('#clear').click();assert(await page.locator('#download').isDisabled());assert.equal(await page.locator('#dimensionFile').inputValue(),'');assert.equal(await page.locator('#materialFile').inputValue(),'');
    await page.goto(new URL('index.html',base).href,{waitUntil:'networkidle'});await page.locator('button[data-tool="product-dimension"]').click();
    const frame=page.frameLocator('iframe[data-tool="product-dimension"]');await upload(frame,'dimension',bytes,'合成维度.xlsx');await upload(frame,'material',material,'合成物料.xlsx');await confirmedReady(frame);
    await page.locator('button[data-tool="funds"]').click();await page.locator('button[data-tool="product-dimension"]').click();await ready(frame,'切换工具保留人工确认');assert.match(await frame.locator('#dimensionReference').innerText(),/合成维度.xlsx/);assertOutput(await download(page,frame));
    await frame.locator('#remove-material').click();assert(await frame.locator('#download').isDisabled(),'移除物料重新计算并清除确认');await confirmedReady(frame,'移除文件后的剩余空白重新确认');
    await page.goto(new URL('product-dimension.html',base).href,{waitUntil:'networkidle'});
    const pagedRows=Array.from({length:121},(_,i)=>historyRow('PAGE-'+String(i).padStart(3,'0'),'M-BASE1','MD-BASE1'));
    await upload(page,'dimension',dimensionFixture(pagedRows),'分页维度.xlsx');await confirmedReady(page);
    await allReviews(page);assert.equal(await page.locator('#reviews tbody tr').count(),50);assert(await page.locator('#review-prev').isDisabled());
    await page.locator('#review-next').click();assert.equal(await page.locator('#reviews tbody tr').first().getAttribute('data-code'),'PAGE-050');
    await page.locator('#review-next').click();assert.equal(await page.locator('#reviews tbody tr').count(),21);assert(await page.locator('#review-next').isDisabled());
    await page.locator('#review-search').fill('PAGE-120');assert.equal(await page.locator('#reviews tbody tr').count(),1);assert(await page.locator('#review-prev').isDisabled());
    await page.locator('#review-search').fill('');assert.equal(await page.locator('#reviews tbody tr').count(),50);
    const tableSize=await page.locator('#reviews').evaluate(el=>({height:el.clientHeight,viewport:window.innerHeight}));assert(tableSize.height>=tableSize.viewport*0.79,'确认表格高度随浏览器扩展');
    await allReviews(page);assert.equal(await page.locator('#reviews tr.review').count(),50,'核对区域分页限制');
    await page.locator('#review-next').click();assert.equal(await page.locator('#reviews tr.review').first().getAttribute('data-code'),'PAGE-050');
    await page.locator('#review-prev').click();assert.equal(await page.locator('#reviews tr.review').first().getAttribute('data-code'),'PAGE-000');
    await upload(page,'material',materialFixture([materialRow('OPTIONAL','可移除新增','集团','M-BASE1','轮椅组')]),'可选物料.xlsx');await confirmedReady(page);
    await page.locator('#remove-material').click();await confirmedReady(page,'移除可选物料');
    assert.equal(await page.locator('#materialFile').inputValue(),'');assert.equal((await productRows(page,'OPTIONAL')).length,0);
    await upload(page,'dimension',dimensionFixture(Array.from({length:121},(_,i)=>['REVIEW-'+String(i).padStart(3,'0'),'','人工核对SKU-'+i,'需确认物料'+i,'2026/11/01','待补组'])),'分页核对.xlsx');
    assert(await page.locator('#download').isDisabled());assert.equal(await page.locator('#reviews tr.review').count(),50);
    await page.locator('#review-next').click();assert.equal(await page.locator('#reviews tr.review').first().getAttribute('data-code'),'REVIEW-050');
    await page.locator('#review-search').fill('REVIEW-120');assert.equal(await page.locator('#reviews tr.review').count(),1);assert(await page.locator('#review-prev').isDisabled());
    await page.locator('#reviews .confirm-review').click();assert(await page.locator('#download').isDisabled(),'筛选出的单行确认不跳过其他页未确认项');
    await page.locator('#review-search').fill('');await confirmedReady(page,'跨页逐行确认');
    const reviewedBook=X.read(await download(page,page));assert.equal(X.utils.sheet_to_json(reviewedBook.Sheets[reviewedBook.SheetNames[0]],{header:1}).length,122,'确认后仍保留全部明细');
    await upload(page,'dimension',dimensionFixture(pagedRows),'分页维度.xlsx');await confirmedReady(page);
    const wideZip=await Zip.loadAsync(materialFixture(Array.from({length:150},(_,i)=>materialRow('WIDE-'+i,'宽表物料'+i,'集团','M-BASE1','轮椅组'))));
    const widePath='xl/worksheets/sheet1.xml';
    wideZip.file(widePath,(await wideZip.file(widePath).async('string')).replace(/<dimension[^>]*\/>/,'<dimension ref="A1:XFD200"/>').replace('</sheetData>','<row r="200"><c r="XFD200" t="inlineStr"><is><t>无关远端说明</t></is></c></row></sheetData>'));
    await upload(page,'material',await wideZip.generateAsync({type:'nodebuffer'}),'宽物料表.xlsx');await confirmedReady(page,'仅读取六个必要物料字段');
    assert.doesNotMatch(await page.locator('#issues').innerText(),/跨度过大|远端单元格/);
    const wideBook=X.read(await download(page,page)),wideRows=X.utils.sheet_to_json(wideBook.Sheets[wideBook.SheetNames[0]],{header:1,defval:''});
    assert.equal(wideRows.filter(row=>String(row[0]).startsWith('WIDE-')).length,150,'全部新增物料均保留');
    if(process.env.QA_DIMENSION_FILE){
      await page.goto(new URL('product-dimension.html',base).href,{waitUntil:'networkidle'});
      const realBytes=fs.readFileSync(process.env.QA_DIMENSION_FILE);
      await upload(page,'dimension',realBytes,path.basename(process.env.QA_DIMENSION_FILE));
      if(process.env.QA_MATERIAL_FILE)await upload(page,'material',fs.readFileSync(process.env.QA_MATERIAL_FILE),path.basename(process.env.QA_MATERIAL_FILE));
      assert((await page.locator('#reviews tr.review').count())<=50);
      if(await page.locator('#reviews .confirm-review').count())assert(await page.locator('#download').isDisabled(),'真实未确定信息必须由用户确认');
      // Real business records are inspected only; test automation never confirms or exports them.
      console.log('REAL READ-ONLY:',await page.locator('#counts').innerText(),await page.locator('#enrichment-counts').innerText(),await page.locator('#pending-counts').innerText());
    }
    assert.deepEqual(errors,[]);console.log('PASS: 一级二级历史唯一规律与冲突保护、配件型号可空/非配件仍核对、名称分类与型号候选原文、三级分类/国家/销售区域可留空且可手填、其他未定仍门禁、商品维度单文件自动补全、原重复记录保留、退回学习、未确定字段逐行确认/历史空白补填/确认失效与重复编码隔离、替换清理、未来日期留空、24列分页搜索、前导零/零值、UVW公式缓存、导出回读、辅助表保留、原名下载/重复导入、可选物料移除、布局及首页切换'+(process.env.QA_DIMENSION_FILE?'、真实样表本地验收':''));
  }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
