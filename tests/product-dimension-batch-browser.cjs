const assert=require('node:assert/strict'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),C=require('../product-dimension-core.js');
const base=new URL(process.env.QA_URL||'https://product-dimension.test/');
if(!base.pathname.endsWith('/'))base.pathname+='/';
const headers=[...C.MAPPING.map(([field])=>field),...C.FIELD_HEADERS];
const rows=Array.from({length:54},(_,i)=>[i===1?'0000':String(i).padStart(4,'0'),'','SKU-'+i,'待补商品'+i,'2024/06/01',i===53?'组乙':'组甲']);
rows[2].push('甲线','','',0);
rows[3].push('乙线');

(async()=>{
  const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||(process.platform==='darwin'?'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome':undefined)});
  try {
    const page=await browser.newPage({acceptDownloads:true,viewport:{width:1700,height:1000}}),errors=[];
    page.on('pageerror',e=>errors.push(e.message));
    await page.route('**/*',route=>{
      const req=route.request(),url=new URL(req.url());
      if(url.origin!==base.origin||!['GET','HEAD'].includes(req.method()))return route.abort();
      if(process.env.QA_URL)return route.continue();
      if(!/^\/[\w./-]+$/.test(url.pathname)||url.pathname.includes('..'))return route.abort();
      return route.fulfill({path:path.join(__dirname,'..',url.pathname)});
    });
    await page.goto(new URL('product-dimension.html',base).href);
    let scope=page;
    const $=selector=>scope.locator(selector),click=id=>$('#'+id).click();
    async function upload(data,name,kind='dimension') {
      const book=X.utils.book_new();
      const titles=kind==='material'?C.MAPPING.map(([,field])=>field):headers;
      X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([titles,...data]),'商品维度');
      await $('#'+kind+'File:enabled').setInputFiles({name,mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}))});
      await $('#'+kind+'File:enabled').waitFor();
      await $('.batch-row').first().waitFor();
    }
    const line=$('#reviews input[data-code="0004"][data-field="销售产品线"]');
    async function editLine(value){await line.fill(value);await line.dispatchEvent('change');}
    await upload(rows,'批量核对.xlsx');
    await editLine('123');
    await click('batch-all');
    assert(await $('#batch-confirm').isDisabled(),'不能批量确认错误分类');
    await editLine('');
    await $('#review-group').selectOption('组甲');
    await $('#batch-page').check();
    assert.equal(await $('.batch-row:checked').count(),50);
    await click('review-next');
    assert.equal(await $('.batch-row:checked').count(),0);
    await click('batch-all');
    assert.equal(await $('.batch-row:checked').count(),3);
    await $('#review-field').selectOption('销售产品线');
    assert.equal(await $('.batch-row:checked').count(),0,'变更筛选清空跨页选择');
    assert.equal(await $('#reviews tr[data-code="0002"]').count(),0,'排除已有产品线');
    await $('#review-field').selectOption('');
    await $('#review-search').fill('SKU-52');
    assert.equal(await $('.batch-row').count(),1);
    await $('#review-search').fill('');
    await $('.batch-row').first().check();
    await click('batch-edit');
    const batchSeries=$('#batch-dialog input[data-field="销售系列"]');
    await batchSeries.fill('撤销测试');
    await click('batch-apply');
    const firstSeries=$('#reviews input[data-field="销售系列"]').first();
    assert.equal(await firstSeries.inputValue(),'撤销测试');
    await click('batch-undo');
    assert.equal(await firstSeries.inputValue(),'');
    await click('batch-all');
    await $('.batch-row').nth(1).uncheck();
    await click('batch-edit');
    const batch=field=>$('#batch-dialog input[data-field="'+field+'"]');
    await batch('销售产品线').fill('待确认');
    assert(await $('#batch-apply').isDisabled(),'禁止批量写入占位内容');
    await batch('销售产品线').fill('批量线');
    await batch('销售系列').fill('批量系列');
    await click('batch-apply');
    assert(await $('#download').isDisabled(),'只补两列仍需确认其他空白');
    await $('#review-group').selectOption('');
    await click('batch-all');
    await click('batch-confirm');
    await click('batch-cancel');
    assert(await $('#download').isDisabled());
    await click('batch-clear');
    await click('batch-all');
    await click('batch-confirm');
    await click('batch-apply');
    assert(await $('#download').isEnabled());
    await click('batch-undo');
    assert(await $('#download').isDisabled(),'撤销后恢复待确认状态');
    await click('batch-all');
    await click('batch-confirm');
    await click('batch-apply');
    async function readExport(name) {
      const pending=page.waitForEvent('download');
      await click('download');
      const file=await pending,chunks=[];
      assert.equal(file.suggestedFilename(),name);
      for await(const chunk of await file.createReadStream())chunks.push(chunk);
      return X.read(Buffer.concat(chunks),{type:'buffer',cellFormula:true}).Sheets['商品维度'];
    }
    const sheet=await readExport('批量核对.xlsx');
    assert.equal(sheet['!ref'],'A1:X55');
    rows.forEach((row,i)=>{
      const n=i+2,selected=i!==1&&i!==53;
      assert.equal(sheet['A'+n].v,row[0]);
      assert.equal(sheet['G'+n]?.v??'',row[6]||(selected&&i!==4?'批量线':''),'保护非空、手动清空及未选行 G'+n);
      assert.equal(sheet['H'+n]?.v??'',selected?'批量系列':'','同编码按来源行独立处理 H'+n);
      assert.equal(sheet['U'+n].f,'TODAY()');
    });
    assert.equal(sheet.J4.v,0);
    await upload(rows.slice(0,1),'换源.xlsx');
    assert.equal(await $('.batch-row:checked').count(),0);
    assert.equal(await $('#batch-undo:enabled:visible').count(),0);
    assert.equal(await $('#reviews input[data-field="销售系列"]').inputValue(),'');
    assert(await $('#download').isDisabled());
    await upload([['N1','','N-A','新增A','2024/06/01','新分组'],['N2','','N-B','新增B','2024/06/01','新分组']],'新物料.xlsx','material');
    await $('#review-group').selectOption('新分组');
    await click('batch-all');await click('batch-edit');
    assert.equal(await batch('金蝶创建时间').count(),0);
    assert.equal(await batch('结算价').count(),0);
    await batch('销售产品线').fill('新增线');
    await batch('型号').fill('123');
    assert.match(await $('#batch-preview').innerText(),/2 行、4 个空白格/);
    await click('batch-apply');
    for(const code of ['N1','N2'])assert.equal(await $('#reviews input[data-code="'+code+'"][data-field="型号"]').inputValue(),'123');
    await click('remove-material');
    assert.equal(await $('#review-group').inputValue(),'');
    assert(await $('#batch-undo').isDisabled());
    const variants=['U48-A-RD','U48-A-BL','U48-A-PP','U480-A-BL'].map((sku,i)=>
      ['V'+i,sku,sku,'前后折叠手动轮椅'+'红蓝紫蓝'[i]+'色（美国） '+sku.split('-')[0],'2024/06/01','产品/轮椅/手动低靠背轮椅']);
    await upload(variants,'同款物料.xlsx','material');
    const cell=(i,field)=>$('#reviews input[data-code="V'+i+'"][data-field="'+field+'"]');
    async function edit(i,field,value){await cell(i,field).fill(value);await cell(i,field).blur();}
    const productLine=i=>cell(i,'销售产品线'),setLine=(i,value)=>edit(i,'销售产品线',value);
    await $('#review-search').fill('U48-A-RD');
    assert.equal(await $('.batch-row').count(),1);
    await click('batch-all');await click('batch-edit');
    await batch('销售产品线').fill('仅选中行');await click('batch-apply');
    await $('#review-search').fill('');
    assert.equal(await productLine(1).inputValue(),'','批量填写不扩散到未选中行');
    await edit(0,'销售系列','U48');
    assert.equal(await cell(1,'销售系列').inputValue(),'U48','单行维护系列仍能联动');
    assert.equal(await productLine(1).inputValue(),'','同一行手填系列不能让批量产品线向外扩散');
    const models=['U48-RD','U48-BL','U48-PP','U480-BL'];
    for(const [i,model] of models.entries())assert.equal(await cell(i,'型号').inputValue(),model,'型号按本行 SKU 识别');
    await edit(0,'型号','人工红色型号');
    assert.equal(await cell(0,'型号').inputValue(),'人工红色型号');
    assert.equal(await cell(1,'型号').inputValue(),'U48-BL','人工型号不得联动到其他颜色');
    await upload(variants,'同款联动.xlsx','material');
    await $('#review-search').fill('U48-A-RD');
    await setLine(0,'手动轮椅');
    await $('#review-search').fill('');
    for(const i of [1,2])assert.equal(await productLine(i).inputValue(),'手动轮椅','筛选之外的同款同步');
    assert.equal(await productLine(3).inputValue(),'','U480 不能误匹配 U48');
    assert.match(await $('#reviews tr[data-code="V1"]').textContent(),/U48-A-RD/,'提示联动来源');
    await setLine(0,'');
    assert.equal(await productLine(1).inputValue(),'','撤回来源后取消联动');
    await setLine(0,'手动轮椅');
    const related=[
      ['销售系列','U48','H',1],['销售产品分类','全新品','I',2],['场景分组','九大产品线','M',1],
      ['一级品类','轮椅','N',2],['二级分类','手动轮椅','O',1],['三级分类','低靠背轮椅','P',2]
    ];
    await $('#review-filter').selectOption('all');
    for(const [field,value,,source] of related) {
      await edit(source,field,value);
      for(const i of [0,1,2])assert.equal(await cell(i,field).inputValue(),value,field+'独立来源带出');
      assert.equal(await cell(3,field).inputValue(),'',field+'不联动到 U480');
      await edit(source,field,'');
      assert.equal(await cell(0,field).inputValue(),'',field+'清空后撤回');
      assert.equal(await productLine(1).inputValue(),'手动轮椅','其他列联动不受影响');
      await edit(source,field,value);
    }
    for(const i of [0,1,2])assert.equal(await $('#reviews tr[data-code="V'+i+'"] .confirm-review').count(),0,'同款分类和型号齐全后无需确认');
    assert(await $('#download').isDisabled(),'仍有其他不完整行需要确认');
    await click('batch-all');await click('batch-confirm');await click('batch-apply');
    const linked=await readExport('换源.xlsx');
    assert.deepEqual([3,4,5,6].map(n=>linked['Q'+n]?.v),models,'导出 Q 列保留各 SKU 的独立型号');
    for(const [field,value,column] of [['销售产品线','手动轮椅','G'],...related])
      assert.deepEqual([3,4,5,6].map(n=>linked[column+n]?.v??''),[value,value,value,''],field+'联动结果导出回读');
    await $('#review-filter').selectOption('all');
    await setLine(1,'人工指定线');await setLine(0,'更新产品线');
    assert.equal(await productLine(1).inputValue(),'人工指定线','单独手填的行不能被联动改写');
    await click('remove-material');
    const used='二手商品-九大产品线',repack='全新换包装-九大产品线',sku='V58-E-WT-24AH',model='V58-WT-24AH';
    const history=(s,name,category,series,q)=>[s,s,s,name,'2024/06/01','产品/轮椅','电动轮椅',series,category,
      '','','','九大产品线','轮椅','轮椅','电动轮椅',q];
    await upload([rows[0],history(sku,'白色电动轮椅','全新品','V58',model),
      history('K1-V41','二手电动轮椅',used,'V41','K1-V41'),history('RE-V41','全新换包装电动轮椅',repack,'V41','RE-V41')],'退回分类.xlsx');
    const returns=[['JZ-K1-',used],['K1-',used],['RE-',repack],['L-RE-',repack],['JZ-RE-',repack]];
    await upload(returns.map(([prefix],i)=>['V'+i,prefix+sku,prefix+sku,'捐赠V58电动轮椅','2024/06/01','产品/轮椅/退回件']),'退回物料.xlsx','material');
    await $('#review-filter').selectOption('all');
    for(const [i,[prefix,category]] of returns.entries()){
      assert.equal(await cell(i,'销售产品分类').inputValue(),category,prefix+sku);
      assert.equal(await cell(i,'型号').inputValue(),model,prefix+sku);
    }
    await click('batch-all');await click('batch-confirm');await click('batch-apply');
    const returned=await readExport('退回分类.xlsx');
    returns.forEach(([prefix,category],i)=>assert.deepEqual(['C','I','Q'].map(col=>returned[col+(i+6)]?.v),[prefix+sku,category,model]));
    // The homepage iframe expands with its contents. The dialog must stay inside the outer viewport.
    await page.setViewportSize({width:1440,height:900});
    await page.goto(new URL('index.html',base).href);
    await page.locator('button[data-tool="product-dimension"]').click();
    scope=page.frameLocator('iframe[data-tool="product-dimension"]');
    await upload(rows,'内嵌测试.xlsx');
    await click('batch-all');await click('batch-edit');
    const box=await $('#batch-apply').boundingBox();
    assert(box.y>=0&&box.y+box.height<=page.viewportSize().height,'首页批量填写按钮在可见范围内');
    await click('batch-cancel');
    assert.deepEqual(errors,[]);
    console.log('PASS 商品维度跨页选择、多列补填、同款七列独立联动与撤回、型号去地区保留颜色、K1/RE 退回分类及型号、独立确认、撤销、导出回读、换源重置、新增物料及首页弹窗');
  } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
