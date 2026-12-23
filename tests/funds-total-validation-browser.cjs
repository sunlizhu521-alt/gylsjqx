const assert=require('node:assert/strict'),fs=require('node:fs/promises');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixture}=require('./funds-progress-fixtures.cjs');
const write=book=>Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8963/';
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage(),errors=[];page.on('pageerror',e=>errors.push(e.message));
  await page.route('**/*',route=>new URL(route.request().url()).origin===new URL(base).origin?route.continue():route.abort());
  await page.goto(base,{waitUntil:'networkidle'});await page.locator('.tool-tab[data-tool="funds"]').click();
  const frame=page.frameLocator('iframe[data-tool="funds"]'),input=fixture();
  const source=input.negotiated.book.Sheets[input.negotiated.book.SheetNames[0]];
  source.C1.v='对公付款OA流程号';
  X.utils.sheet_add_aoa(source,[
   ['不支付合成','迈德斯特','不支付',900,0,900,'否',46332,'保留人工备注','11月2日－900',900,'一致',900,0],
   ['零额合成','迈德斯特','未提交OA',0,0,0,'是',46332,'不支付待确认','11月2日－0',0,'一致',0,0]
  ],{origin:-1});
  X.utils.sheet_add_aoa(source,[['2026年11月支付','2026年12月支付'],[80,20],[900],[0]],{origin:'O1'});
  X.utils.sheet_add_aoa(source,[['是否谈判分批'],['是'],['是'],['否']],{origin:'Q1'});
  source.I3.c=[{a:'人工',t:'不支付记录仍保留批注'}];
  async function upload(role){await frame.locator('#'+role+'File:not([disabled])').setInputFiles({name:input[role].name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:write(input[role].book)});}
  for(const role of ['ledger','applications','oa','negotiated'])await upload(role);
  async function verify(expectedRows,excluded,monthMismatch=false){
   await frame.locator('#analyze:not([disabled])').click();await frame.locator('#download:not([disabled])').waitFor();
   assert.equal(await frame.locator('#pendingCount').innerText(),'0');
   assert.match(await frame.locator('#totalValidationStats').innerText(),new RegExp(`核对 ${expectedRows.length} 条；已排除“不支付” ${excluded} 条`));
   const snapshot=()=>frame.locator('#totalValidationPreview').evaluate(el=>({headers:[...el.querySelectorAll('th')].map(e=>e.textContent),rows:[...el.querySelectorAll('tbody tr')].map(tr=>[...tr.cells].map(td=>td.textContent))}));
   const preview=await snapshot(),event=page.waitForEvent('download');await frame.locator('#download').click();const download=await event;
   const output=X.read(await fs.readFile(await download.path()),{cellNF:true});
   assert(!output.Sheets.总额校验核对,'下载不再生成总额校验工作表');
   const total=C.build(input).totalValidation,grid=[total.headers,...total.rows.map(row=>row.map(cell=>cell.v??''))];
   assert.deepEqual(grid[0],C.TOTAL_VALIDATION_HEADERS);assert.deepEqual(grid.slice(1).map(r=>r[2]),expectedRows);
   assert.equal(grid[0].length,19);assert.equal(grid.length,expectedRows.length+1);
   if(expectedRows.includes(2)){
    const first=grid[1];assert.equal(first[5],100);assert.equal(first[9],100,'总额相等也要按月核对');
    assert.equal(first[17],monthMismatch?'不一致':'一致');
    if(monthMismatch){for(const part of ['2026年11月','2026年12月','谈判明细J2合计100.00','月度支付O2金额80.00','差额20.00','月度支付P2金额20.00','差额-20.00'])assert(first[18].includes(part),part);}
    else assert.doesNotMatch(first[18],/差额/,'改正月份后旧提示清除');
   }
   assert.deepEqual(preview.headers,grid[0]);assert.equal(preview.rows.length,expectedRows.length);
   for(let r=0;r<expectedRows.length;r++)for(let c=0;c<grid[0].length;c++)assert.equal(preview.rows[r][c],X.utils.format_cell(total.rows[r][c]));
   assert.deepEqual(await snapshot(),preview,'下载后预览与下载前一致');
   const original=output.Sheets.谈判付款,gridWithHeader=X.utils.sheet_to_json(original,{header:1,defval:''}),rows=gridWithHeader,headers=rows[0];
   assert.equal(original['!autofilter'].ref,original['!ref'],'筛选仍在原表头行');
   const col=names=>headers.findIndex(h=>names.includes(h));
   assert.equal(rows.length,4,'原谈判付款三条记录均保留');
   for(let r=1;r<=3;r++){
    // Explicit nonpayment markers survive OA matching and export.
    assert.equal(rows[r][col(['合同编号'])],source['C'+(r+1)].v);
    assert.equal(rows[r][col(['本次申请付款金额'])],source['D'+(r+1)].v);
   }
   assert.equal(rows[2][col(['备注'])],'保留人工备注');
   assert.equal(original[X.utils.encode_cell({r:2,c:col(['备注'])})].c[0].t,'不支付记录仍保留批注');
   const ref=h=>X.utils.encode_cell({r:1,c:col([h])});
   assert.equal(original[ref('剩余付款金额')].f,ref('本次申请付款金额')+'-'+ref('已付金额'),'原金额公式跟随列移动');
   if(source.D2.z===C.USD_FORMAT){
    assert.equal(preview.rows[0][5],'$100.00');
    assert.equal(original[ref('本次申请付款金额')].w,'$100.00');
    assert.equal(output.Sheets.谈判付款付款表付款节奏.G2.w,'$40.00');
    assert.equal(output.Sheets.谈判付款付款表付款节奏.G3.w,'$60.00');
   }
  }
  await verify([2,4],1,true);
  source.O2.v=100;source.P2.v=0;await upload('negotiated');await verify([2,4],1);
  source.C3.v='未提交OA';await upload('negotiated');await verify([2,3,4],0);
  source.D2.z=C.USD_FORMAT;source.J2.v='11月2日-$40\n11月9日-$60';
  input.ledger.book.Sheets['对账明细-李奇'].H2.z=C.USD_FORMAT;
  await upload('ledger');await upload('negotiated');await verify([2,3,4],0);
  delete source.D2.z;
  for(const r of [2,3,4])source['C'+r].v='不支付';await upload('negotiated');await verify([],3);
  assert.deepEqual(errors,[]);console.log(JSON.stringify({status:'PASS',base,monthlyMismatch:true,correctedMonths:true,excluded:true,sourcePreserved:true,replacement:true,allExcluded:true,pageValidationRetained:true,totalValidationSheetRemoved:true}));
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
