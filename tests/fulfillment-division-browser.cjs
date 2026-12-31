const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright'),assert=require('node:assert/strict'),fs=require('node:fs/promises');
const X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-core.js');
const divisions=['海外事业一部','海外事业二部','国内事业部','全球招商事业部'];
function fixture(departments){
 const book=X.utils.book_new();
 for(const name of [...C.SHEETS,'孙立柱']){
  const rows=name==='徐英'?departments.map((d,i)=>C.COLUMNS.map(k=>({'事业部':d,'销售分渠道':'原渠道','物料编码':'M'+i,'未交付数量':i,'下单日期':'2024年1月12日','下单月份':'2026年10月23日','合同约定交期':'10月陆续交货','OA备货单号':'OA'+i,'采购订单号':'000-ORDER-'+i})[k]??'')):name==='孙立柱'&&departments.includes(divisions[0])?[C.COLUMNS.map(k=>({'事业部':divisions[0],'销售分渠道':'原渠道','物料编码':'SUN','采购订单号':'SUN-ORDER','未交付数量':99})[k]??'')]:[];
  X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([C.COLUMNS,...rows]),name);
 }
 return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.goto(new URL('fulfillment.html',process.env.QA_URL||'http://127.0.0.1:8940/').href);
  await page.waitForFunction(()=>!document.getElementById('file').disabled);
  for(const d of divisions)assert(await page.locator('[data-download-division="'+d+'"]').isDisabled());
  const departments=[...divisions,divisions[0],'全球招商部','海外事业一部附属','全球招商部附属',''];
  await page.locator('#file').setInputFiles({name:'订单2026.10.23更新版.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:fixture(departments)});
  const checks=page.locator('#division-items select');
  await checks.first().waitFor();await page.reload();await checks.first().waitFor();
  assert.equal(await checks.count(),3);
  assert(await page.locator('#download').isDisabled());
  for(const d of divisions)assert(await page.locator('[data-download-division="'+d+'"]').isDisabled());
  const resolved=[...departments.slice(0,5),'全球招商事业部','品牌市场部','销售部-工厂','供应链管理中心'];
  for(let i=0;i<3;i++)await checks.nth(i).selectOption({label:resolved[6+i]});
  await page.waitForFunction(()=>!document.getElementById('download').disabled);
  for(const d of divisions){
   const event=page.waitForEvent('download');await page.locator('[data-download-division="'+d+'"]').click();const dl=await event;
   assert.equal(dl.suggestedFilename(),'订单2026.10.23汇总版-'+d+'_V1.xlsx');
   const w=X.read(await fs.readFile(await dl.path()),{type:'buffer',cellNF:true,cellStyles:true});
   assert.deepEqual(w.SheetNames,['汇总表']);
   const rows=X.utils.sheet_to_json(w.Sheets.汇总表,{header:1,defval:''});
   assert.deepEqual(rows[0],C.SUMMARY_COLUMNS);assert.equal(rows[0][4],'下单月份');assert.equal(rows[0].length,23);
   assert.deepEqual(rows.slice(1).map(r=>r[10]),[...resolved.flatMap((name,i)=>name===d?['M'+i]:[]),...(d===divisions[0]?['SUN']:[])]);
   assert.equal(rows[0][5],'采购订单号');assert.equal(rows[0][6],'OA流程号');
   assert.deepEqual(rows.slice(1).map(r=>r[5]),[...resolved.flatMap((name,i)=>name===d?['000-ORDER-'+i]:[]),...(d===divisions[0]?['SUN-ORDER']:[])]);
   assert(rows.slice(1).every(r=>r[1]===d && r[0]===(r[10]==='SUN'?'孙立柱':'徐英')));assert.equal(w.Sheets.汇总表.E2.t,'s');assert.equal(w.Sheets.汇总表.E2.z,'@');assert.equal(w.Sheets.汇总表.E2.v,'2026年10月');
   for(let r=1;r<rows.length;r++)for(const [c,field]of C.SUMMARY_COLUMNS.entries()){
    const cell=w.Sheets.汇总表[X.utils.encode_cell({r,c})];
    if(C.QUANTITY_FIELDS.includes(field)){if(cell?.v!==''){assert.equal(cell.t,'n');assert.equal(cell.z,'0');}}
    else{assert.equal(cell.t,'s');assert.equal(cell.z,'@');}
   }
   const delivery=w.Sheets.汇总表.T2;assert.equal(delivery.v,'2026年10月31日');assert.equal(delivery.t,'s');assert.equal(delivery.z,'@');
   assert.equal(w.Sheets.汇总表.A1.s.fgColor.rgb,'315B9D');
   if(d===divisions[0])assert.equal(rows[1][13],0);
  }
  const full=page.waitForEvent('download');await page.locator('#download').click();const w=X.read(await fs.readFile(await(await full).path()),{type:'buffer',cellNF:true});
  assert.deepEqual(w.SheetNames,['汇总表','系列对比',...C.SHEETS,'孙立柱']);
  assert.deepEqual(X.utils.sheet_to_json(w.Sheets.汇总表).map(r=>r.事业部),[...resolved,divisions[0]]);
  assert(X.utils.sheet_to_json(w.Sheets.系列对比).every(r=>C.DIVISIONS.includes(r.事业部)));
  assert.deepEqual(X.utils.sheet_to_json(w.Sheets.徐英,{defval:''}).map(r=>r.事业部),departments);
  // Resolve the previous sheet after uploading the next version; no decisions leak into a replacement.
  for(let r=1;r<=departments.length;r++)for(const [c,field]of C.COLUMNS.entries()){
   const cell=w.Sheets.徐英[X.utils.encode_cell({r,c})];
   if(field==='下单日期'||field==='下单月份'){assert.equal(cell.t,'n');assert.equal(cell.z,field==='下单月份'?'yyyy"年"m"月"':'yyyy"年"m"月"d"日"');}
   else if(C.QUANTITY_FIELDS.includes(field)){assert.match(cell.z,/^0(?:\.0+)?$/);if(cell.v!=='')assert.equal(cell.t,'n');}
   else{assert.equal(cell.t,'s');assert.equal(cell.z,'@');}
  }
  assert.equal(w.Sheets.徐英.Q2.v,'10月陆续交货','原工作表交期保留原文字，汇总表才展开为完整日期');
  await page.locator('#file').setInputFiles({name:'仅国内.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:fixture(['国内事业部'])});
  await page.waitForFunction(()=>!document.getElementById('file').disabled);
  for(let i=0;i<await checks.count();i++)await checks.nth(i).selectOption({label:resolved[6+i]});
  for(const d of divisions.filter(d=>d!=='国内事业部'))assert(await page.locator('[data-download-division="'+d+'"]').isDisabled());
  assert(!(await page.locator('[data-download-division="国内事业部"]').isDisabled()));
  const invalid=X.read(fixture(['全球招商部']),{type:'buffer'});
  invalid.Sheets.徐英[X.utils.encode_cell({r:1,c:C.COLUMNS.indexOf('未交付数量')})]={t:'s',v:'数量不明'};
  await page.locator('#file').setInputFiles({name:'数量异常.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:Buffer.from(X.write(invalid,{type:'buffer',bookType:'xlsx'}))});
  await page.waitForFunction(()=>!document.getElementById('file').disabled);
  assert.match(await page.locator('#quantityStatus').innerText(),/未通过/);
  for(const d of divisions)assert(await page.locator('[data-download-division="'+d+'"]').isDisabled());
  assert.deepEqual(errors,[]);
  console.log('PASS four division-only downloads including 全球招商事业部, exact matching, row order, zero/date/style, cache restore, full export, empty groups and failed quantity validation');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
