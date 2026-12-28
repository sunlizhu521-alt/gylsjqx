const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const root = path.resolve(__dirname,'..'), vendorRoot = process.env.QA_VENDOR_ROOT || root;
const X = require(path.join(vendorRoot,'vendor/xlsx.full.min.js'));
const base = new URL(process.env.QA_URL || 'https://quarter-budget-currency.test/');
if (!base.pathname.endsWith('/') && !base.pathname.endsWith('.html')) base.pathname += '/';
const appURL = new URL('quarter-budget.html',base).href;

function workbook(name,rows) {
 const book = X.utils.book_new();
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet(rows),name);
 return Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
}
const ledger = (supplier,oa,amount) => [supplier,'迈德斯特',oa,'货款',amount,'2026-12-10','否',0,'否'];
const manual = (supplier,oa,amount) => ['正常付款-正常对账表','李奇',supplier,'迈德斯特',oa,'货款',amount,'2026年12月',''];
const files = {
 negotiated:workbook('谈判付款付款表付款节奏',[
  ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','付款日期','是否已付款'],
  ['谈判付款-谈判付款表','李奇','跨分类','迈德斯特','CUR005','货款',1000000,'2026-12-25','否']
 ]),
 ledger:workbook('对账明细-李奇',[
  ['供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','应付时间','是否谈判付款','已付款金额','是否结清'],
  ledger('美元格式','CUR001',{t:'n',v:107748.07,z:'"$"#,##0.00'}),
  ledger('同额不同币种','CUR002','$1,234.50'),
  ledger('人民币','CUR003',300),
  ['缺月份美元','VOCIC','','四柜尾款',{t:'n',v:107748.07,z:'"$"#,##0.00'},'','否',0,'否']
 ]),
 budget:workbook('李奇',[['预估付款月份','供应商名称','付款主体','摘要','申请付款金额','已支付未支付','分类','跟单员']]),
 manualBudget:workbook('Sheet1',[
  ['分类','创跟单员','供应商','付款主体','对公付款0A流程号','摘要','OA-申请付款金额','预估付款月份','付款时间'],
  manual('美元格式','CUR001','$107,748.07'),manual('同额不同币种','CUR002',1234.50),
  manual('人民币','CUR003',300),manual('手工美元','CUR004','$12.02'),
  ['正常付款-谈判付款表','李奇','跨分类','迈德斯特','CUR005','货款',1000000,'2026年12月','2026-12-25'],
  ['正常付款-正常对账表','李奇','缺月份美元','VOCIC','','','$107,748.07','2026年12月','2026-12-26']
 ])
};

(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
 try {
  const ctx=await browser.newContext({acceptDownloads:true}),errors=[];
  let rateAvailable=false;
  await ctx.route('**/*',route=>{
   const req=route.request(),url=new URL(req.url());
   if(url.origin==='https://www.chinamoney.com.cn'&&url.pathname==='/ags/ms/cm-u-bk-ccpr/CcprHisNew'&&req.method()==='GET'){
    const headers={'access-control-allow-origin':'*'};
    if(!rateAvailable)return route.fulfill({headers,status:503,body:''});
    const date=new Date(Date.now()+8*3600000).toISOString().slice(0,10);
    return route.fulfill({headers,json:{head:{rep_code:'200'},data:{head:['USD/CNY'],searchlist:['USD/CNY'],endDate:date},records:[{date,values:['7.1234']}]}});
   }
   if(url.origin!==base.origin||!['GET','HEAD'].includes(req.method()))return route.abort();
   if(process.env.QA_URL)return route.continue();
   const relative=decodeURIComponent(url.pathname).slice(1);
   if(relative.includes('..'))return route.abort();
   const local=path.join(root,relative),file=fs.existsSync(local)?local:path.join(vendorRoot,relative);
   if(!fs.existsSync(file)||!fs.statSync(file).isFile())return route.fulfill({status:404,body:''});
   return route.fulfill({path:file});
  });
  const page=await ctx.newPage();page.on('pageerror',e=>errors.push(e.message));
  await page.goto(appURL,{waitUntil:'networkidle'});await page.waitForFunction(()=>window.QuarterBudgetToolReady);
  await page.locator('#budgetStartMonth').fill('2026-12');await page.locator('#budgetStartMonth').dispatchEvent('change');
  for(const [role,buffer] of Object.entries(files)){
   const name=role+'-currency.xlsx';
   await page.locator('#'+role+'File:not([disabled])').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer});
   await page.waitForFunction(({role,name})=>document.getElementById('reference-'+role).textContent.startsWith('已读取：'+name),{role,name});
  }
  await page.locator('#fx-retry:visible:not([disabled])').waitFor();
  assert(await page.locator('#download').isDisabled(),'未获取中间价不能导出整理结果');
  rateAvailable=true;
  await page.locator('#fx-retry').click();
  await page.locator('#fx-status').filter({hasText:'7.1234'}).waitFor();
  const totals=await page.locator('#comparison-totals strong').evaluateAll(nodes=>nodes.map(el=>el.textContent.replace(/[,\s]/g,'')));
  // 手工美元合计直接换算为 1535150.83，逐笔折算后相加应为 1535150.82。
  assert.deepEqual(totals,['2544159.04','2536685.32','7473.72'],'系统和手工各自按逐笔人民币金额汇总后计算差额');
  function checkNote(note,usd,cny){
   const text=String(note).replace(/[,\s]/g,'');
   for(const expected of ['美元',usd,'7.1234','人民币',cny])assert(text.includes(expected),note+' 缺少 '+expected);
  }
  const rows=await page.locator('#preview tbody tr').evaluateAll(elements=>elements.map(tr=>[...tr.cells].map(td=>td.innerText.replace(/[,\s]/g,''))));
  assert.equal(rows.length,7);
  function checkPairs(table){
   for(const [supplier,oa,category,source] of [
    ['跨分类','CUR005','谈判付款-谈判付款表','谈判付款付款表付款节奏'],
    ['缺月份美元','','正常付款-正常对账表','对账明细-李奇']
   ]){
    const found=table.filter(r=>r[3]===supplier);
    assert.equal(found.length,1,supplier+' 应只出现一行');
    const r=found[0];
    assert.deepEqual([r[0],r[1],r[5],r[12]],['2026年12月',category,oa,'一致']);
    assert(r[13].includes(source)&&r[14].includes('Sheet1'),supplier+' 应保留双方来源');
   }
  }
  checkPairs(rows);
  for(const col of [7,9,10]){
   assert.equal(rows.find(r=>r[3]==='缺月份美元')[col],'767532.60');
   assert.equal(rows.find(r=>r[5]==='CUR005')[col],'1000000.00');
  }
  const matched=rows.find(r=>r[5]==='CUR001');
  assert.equal(matched[12],'一致');for(const col of [7,9,10])assert.equal(matched[col],'767532.60');
  checkNote(matched[15],'107748.07','767532.60');
  checkNote(rows.find(r=>r[5]==='CUR004')[15],'12.02','85.62');
  assert.deepEqual(rows.filter(r=>r[5]==='CUR002').map(r=>r[12]).sort(),['仅系统有','仅手工有'].sort(),'同额同 OA 但币种不同，不能认定一致');
  assert.equal(rows.find(r=>r[5]==='CUR002'&&r[12]==='仅系统有')[7],'8793.84');
  assert(await page.locator('#download').isDisabled());await page.locator('#download-monthly').click();
  const pending=page.waitForEvent('download');await page.locator('#month-download-confirm').click();
  const stream=await (await pending).createReadStream(),chunks=[];
  for await(const chunk of stream)chunks.push(chunk);
  const book=X.read(Buffer.concat(chunks),{type:'buffer',cellNF:true});
  assert.deepEqual(book.SheetNames,['2026年12月']);
  const sheet=book.Sheets['2026年12月'],data=X.utils.sheet_to_json(sheet,{header:1,defval:''});
  checkPairs(data.slice(1));
  const line=(oa,status)=>data.findIndex(r=>r[5]===oa&&r[12]===status)+1;
  function checkAmount(address,value){
   const cell=sheet[address];assert.equal(cell.t,'n');assert.equal(cell.v,value);
   assert.equal(cell.z,'0.00',address+' 人民币金额格式');
  }
  const match=line('CUR001','一致'),only=line('CUR004','仅手工有');
  for(const col of ['H','J','K']){
   checkAmount(col+match,767532.60);
   checkAmount(col+line('CUR005','一致'),1000000);
   checkAmount(col+line('','一致'),767532.60);
  }
  checkAmount('J'+line('CUR002','仅系统有'),8793.84);checkAmount('K'+line('CUR002','仅手工有'),1234.5);
  checkAmount('H'+line('CUR003','一致'),300);checkAmount('K'+only,85.62);
  checkAmount('L'+match,0);checkAmount('L'+only,-85.62);
  assert.equal(data[0][17],'备注');
  checkNote(data[match-1][17],'107748.07','767532.60');
  checkNote(data[only-1][17],'12.02','85.62');
  assert.doesNotMatch(data[line('CUR003','一致')-1][17],/美元|7\.1234/);
  assert.equal(data[only-1][8],'','手工月份不能补造付款日');assert.match(data[only-1][16],/待确认/);
  assert.deepEqual(errors,[]);console.log(JSON.stringify({status:'PASS',base:appURL,currencyTotals:true,monthlyCurrencyExport:true,systemCategory:true,manualMonth:true}));
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
