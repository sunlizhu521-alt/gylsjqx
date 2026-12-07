const assert = require('node:assert/strict'), fs = require('node:fs'), os = require('node:os'), path = require('node:path');
const {chromium} = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const X = require('../vendor/xlsx.full.min.js'), C = require('../shipping-forecast-core.js');
const {fixture} = require('./helpers/shipping-forecast-fixture.cjs');
const base = process.env.QA_URL || 'http://127.0.0.1:8957/';
const kinds = ['division','product','forecast'], books = fixture();
const uploads = Object.fromEntries(kinds.map(kind => [kind, {name:'合成-' + kind + '.xlsx', mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer:Buffer.from(X.write(books[kind],{type:'buffer',bookType:'xlsx'}))}]));
const expected = C.calculate(Object.fromEntries(kinds.map(kind=>[kind,C.parse(books[kind],kind)])));
async function load(page, files = uploads) { for (const kind of kinds) await page.locator('#' + kind + 'File').setInputFiles(files[kind]); await page.locator('#results:not([hidden])').waitFor(); }
async function download(page, id, check) {
  const event = page.waitForEvent('download'); await page.locator('#' + id).click(); const file = await event;
  const dest = path.join(os.tmpdir(), 'shipping-forecast-browser-' + Date.now() + '.xlsx');
  await file.saveAs(dest); const b = X.read(fs.readFileSync(dest),{type:'buffer',cellNF:true}); fs.unlinkSync(dest);
  check(b.Sheets.发货预估, file.suggestedFilename());
}
(async () => {
  const browser = await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'}), errors=[];
  try {
    const context = await browser.newContext({acceptDownloads:true,viewport:{width:1440,height:1050}}), page = await context.newPage();
    page.on('pageerror', e => errors.push(e.message)); await page.goto(new URL('shipping-forecast.html',base).href);
    await load(page);
    assert.match(await page.locator('#count').innerText(), /共 45 行，筛选后 45 行/);
    assert.equal(await page.locator('#body tr').count(),20);
    await page.locator('#next').click(); assert.match(await page.locator('#pageInfo').innerText(),/第 2 \/ 3 页/);
    await page.locator('#buyerFilter').selectOption('徐英'); await page.locator('#shortFilter').selectOption('乙');
    assert.match(await page.locator('#count').innerText(),/筛选后 0 行/); assert.equal(await page.locator('#downloadFiltered').isDisabled(),true);
    await page.locator('#shortFilter').selectOption('甲'); assert.match(await page.locator('#pageInfo').innerText(),/第 1 \/ 3 页/);
    await download(page,'downloadFiltered',(s,name)=>{assert.equal(s['!ref'],'A1:S44');assert.match(name,/^计划部-发货预估-\d{4}-\d{2}-\d{2}-V1\.xlsx$/);assert.equal(s.K3.v,1.23456789);assert.equal(s.K3.z,'0.00');});
    await download(page,'downloadAll',(s,name)=>{assert.equal(s['!ref'],'A1:S46');assert.match(name,/-V2\.xlsx$/);});
    await page.locator('#clearFilters').click(); await page.locator('#buyerFilter').selectOption(C.MISSING);
    assert.match(await page.locator('#count').innerText(),/筛选后 1 行/);
    await page.locator('#clearFilters').click();
    await page.screenshot({path:path.join(os.tmpdir(),'shipping-forecast-desktop.png'),fullPage:true});
    const height=await page.locator('#preview').evaluate(el=>el.clientHeight);
    await page.setViewportSize({width:1440,height:800}); await page.waitForTimeout(100);
    assert(await page.locator('#preview').evaluate(el=>el.clientHeight)<height);
    await page.setViewportSize({width:390,height:844}); await page.screenshot({path:path.join(os.tmpdir(),'shipping-forecast-mobile.png'),fullPage:true});
    assert(await page.evaluate(()=>document.documentElement.scrollWidth<=window.innerWidth+1));
    const bad={name:'损坏.xlsx',mimeType:uploads.forecast.mimeType,buffer:Buffer.from('invalid')};
    await page.locator('#forecastFile').setInputFiles(bad); await page.locator('#forecastReference').filter({hasText:'读取失败'}).waitFor();
    assert.equal(await page.locator('#results').isHidden(),true); assert.equal(await page.locator('#downloadAll').isDisabled(),true);
    await page.locator('#forecastFile').setInputFiles(uploads.forecast); await page.locator('#results:not([hidden])').waitFor();
    assert.equal(await page.locator('#buyerFilter').inputValue(),'');
    await page.locator('#clear-product').click(); assert.equal(await page.locator('#results').isHidden(),true);
    await page.locator('#productFile').setInputFiles(uploads.product); await page.locator('#results:not([hidden])').waitFor();
    // New selection and removal must invalidate in-flight worker results.
    await page.locator('#forecastFile').setInputFiles(uploads.forecast); await page.locator('#clear-forecast').click();
    await page.waitForTimeout(150); assert.equal(await page.locator('#results').isHidden(),true);
    await page.locator('#forecastFile').setInputFiles(uploads.forecast); await page.locator('#results:not([hidden])').waitFor();
    await download(page,'downloadAll',(s,name)=>assert.match(name,/-V3\.xlsx$/));
    await page.setViewportSize({width:1440,height:1050}); await page.goto(base);
    await page.locator('.tool-tab[data-tool="shipping-forecast"]').click();
    const frame=page.frameLocator('iframe[data-tool="shipping-forecast"]'); await load(frame);
    await frame.locator('#buyerFilter').selectOption('李奇');
    await page.locator('.tool-tab[data-tool="stock-ship"]').click(); await page.locator('.tool-tab[data-tool="shipping-forecast"]').click();
    assert.equal(await frame.locator('#buyerFilter').inputValue(),'李奇');
    assert.match(await frame.locator('#count').innerText(),/筛选后 41 行/);
    const iframe=page.locator('iframe[data-tool="shipping-forecast"]'); const before=await iframe.evaluate(e=>e.clientHeight);
    await page.waitForTimeout(250); assert(Math.abs(await iframe.evaluate(e=>e.clientHeight)-before)<3,'iframe高度无循环增长');
    await page.screenshot({path:path.join(os.tmpdir(),'shipping-forecast-embedded.png'),fullPage:true});
    await page.reload(); const restored=page.frameLocator('iframe[data-tool="shipping-forecast"]');
    assert.equal(await restored.locator('#results').isHidden(),true);
    assert.equal(await restored.locator('#forecastFile').evaluate(el=>el.files.length),0);
    if (process.env.SHIPPING_REAL_FILES) {
      const files=JSON.parse(process.env.SHIPPING_REAL_FILES);
      await page.goto(new URL('shipping-forecast.html',base).href); await load(page,files);
      const real=C.calculate(Object.fromEntries(kinds.map(kind=>[kind,C.parse(X.read(fs.readFileSync(files[kind]),{cellDates:false}),kind)])));
      assert.match(await page.locator('#count').innerText(),new RegExp('共 '+real.rows.length+' 行'));
      await download(page,'downloadAll',s=>{
        assert.equal(X.utils.decode_range(s['!ref']).e.r,real.rows.length);
        real.rows.forEach((row,r)=>row.values.forEach((value,c)=>{
          const cell=s[X.utils.encode_cell({r:r+1,c})]; assert.equal(cell?.v??'',value??'');
          if(real.quantityColumns.includes(c)&&value!=null){assert.equal(cell.t,'n');assert.equal(cell.z,'0.00');}
        }));
      });
      console.log('PASS 真实文件浏览器上传与下载逐格核验：'+real.rows.length+' 行。');
    }
    assert.equal(expected.rows.length,45); assert.deepEqual(errors,[]);
    console.log('PASS 发货预估：三槽上传、组合筛选、跨页下载、续版、异常恢复、移除、切换保留、刷新、桌面与窄屏。');
    await context.close();
  } finally { await browser.close(); }
})().catch(e=>{console.error(e);process.exitCode=1;});
