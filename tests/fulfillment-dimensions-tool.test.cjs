const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs');
const X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-core.js'),D=require('../fulfillment-dimensions.js'),V=require('../fulfillment-validation.js'),P=require('../fulfillment-purchase.js');
const flush=async()=>{for(let i=0;i<15;i++)await new Promise(resolve=>setImmediate(resolve));};
function db(){
 const records=new Map();let failure=false;
 return {records,setFailure:v=>failure=v,open(){const req={};setImmediate(()=>{
  if(failure){req.error=Error('缓存故障');req.onerror();return;}
  req.result={close(){},transaction(){const tx={};tx.objectStore=()=>Object.fromEntries(['get','put','delete'].map(action=>[action,(a,b)=>{const op={};setImmediate(()=>{const key=action==='put'?b:a;if(action==='put')records.set(key,a);if(action==='delete')records.delete(key);op.result=action==='get'?records.get(key):undefined;op.onsuccess?.();setImmediate(()=>tx.oncomplete?.());});return op;}]));return tx;}};req.onsuccess();
 });return req;}};
}
function file(name,headers,rows){const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...rows]),'维度');const bytes=X.write(book,{type:'array',bookType:'xlsx'});return {name,bytes,size:bytes.byteLength,lastModified:1,arrayBuffer:async()=>bytes};}
function fulfillment(qty){const book=X.utils.book_new(),record={'运营':'员工甲','事业部':'全球招商部','销售分渠道':'旧渠道','下单月份':'2026年11月','物料编码':'001','供应商简称':'甲供应商','系列':'A','采购订单号':'CGDD001','未交付数量':qty};for(const name of C.SHEETS)X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([C.COLUMNS,...(name==='徐英'?[C.COLUMNS.map(key=>record[key]??(C.QUANTITY_FIELDS.includes(key)?0:''))]:[])]),name);return book;}
function harness(database){
 const elements=new Map(),document={getElementById(id){if(!elements.has(id))elements.set(id,{disabled:false,hidden:false,value:'',files:[],textContent:'',innerHTML:'',click(){return this.onclick?.();}});return elements.get(id);},querySelectorAll(){return [];}};
 const window={},context=vm.createContext({window,document,indexedDB:database,FulfillmentCore:C,FulfillmentDimensions:D,FulfillmentValidation:V,FulfillmentPurchase:P,XLSX:X,ArrayBuffer,Uint8Array,console,setTimeout,clearTimeout,
  FulfillmentValues:{prepare:async bytes=>({bytes,book:X.read(bytes,{type:'array'}),issues:[],formulaCount:0,correctedCount:0})},localStorage:{getItem:()=>null,setItem(){}}});
 vm.runInContext(fs.readFileSync(require.resolve('../fulfillment-cache.js'),'utf8'),context);context.FulfillmentCache=window.FulfillmentCache;
 vm.runInContext(fs.readFileSync(require.resolve('../fulfillment-tool.js'),'utf8'),context);
 const get=id=>document.getElementById(id);
 return {get,cache:window.FulfillmentCache,upload:async(kind,f)=>{get(kind+'-file').files=[f];await get(kind+'-file').onchange();},uploadCurrent:async qty=>{const bytes=X.write(fulfillment(qty),{type:'array',bookType:'xlsx'});get('file').files=[{name:'履约2026.11.13-11.19.xlsx',size:bytes.byteLength,arrayBuffer:async()=>bytes}];await get('file').onchange();}};
}

test('上传维度重算预览与分组，恢复缓存、移除、失败替换均不推进固定历史',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const before=structuredClone(database.records.get('history'));
 await h.upload('roster',file('花名册.xlsx',['姓名','一级部门'],[['员工甲','海外事业一部']]));
 assert.match(h.get('preview').innerHTML,/海外事业一部/);assert.equal(h.get('download').disabled,false);
 await h.upload('channels',file('渠道.xlsx',['运营','销售分渠道','事业部'],[['员工甲','渠道A','海外事业一部']]));
 assert.match(h.get('preview').innerHTML,/渠道A/);assert.doesNotMatch(h.get('preview').innerHTML,/旧渠道/);assert.match(h.get('review-preview').innerHTML,/已更新/);assert.deepEqual(structuredClone(database.records.get('history')),before);
 const restored=harness(database);await flush();assert.match(restored.get('roster-reference').textContent,/缓存恢复/);assert.match(restored.get('channels-reference').textContent,/缓存恢复/);assert.match(restored.get('preview').innerHTML,/渠道A/);assert.equal(restored.get('download').disabled,false);
 await restored.upload('channels',file('错表.xlsx',['姓名'],[['员工甲']]));assert.match(restored.get('channels-reference').textContent,/新文件未保存/);assert.match(restored.get('preview').innerHTML,/渠道A/);
 database.setFailure(true);await restored.upload('roster',file('替换.xlsx',['姓名','一级部门'],[['员工甲','国内事业部']]));assert.match(restored.get('roster-reference').textContent,/缓存故障/);assert.match(restored.get('preview').innerHTML,/海外事业一部/);
 await restored.get('roster-clear').onclick();assert.match(restored.get('roster-reference').textContent,/清除失败/);assert.match(restored.get('preview').innerHTML,/海外事业一部/);
 database.setFailure(false);await restored.get('channels-clear').onclick();assert.match(restored.get('preview').innerHTML,/旧渠道/);assert.equal(database.records.has('dimension-channels'),false);
 await restored.get('roster-clear').onclick();assert.match(restored.get('preview').innerHTML,/全球招商事业部/);assert.deepEqual(structuredClone(database.records.get('history')),before);
});
test('先上传维度后传履约、重复上传、处理中禁用下载、错误缓存可清除',async()=>{
 const database=db(),h=harness(database);await flush();const roster=file('花名册.xlsx',['姓名','一级部门'],[['员工甲','国内事业部']]);
 await h.upload('roster',roster);assert.equal(h.get('download').disabled,true);await h.uploadCurrent(10);assert.match(h.get('preview').innerHTML,/国内事业部/);
 const before=structuredClone(database.records.get('history'));await h.uploadCurrent(10);assert.deepEqual(structuredClone(database.records.get('history')),before);
 let release;const pending=h.upload('roster',{...roster,arrayBuffer:()=>new Promise(resolve=>release=resolve)});assert.equal(h.get('download').disabled,true);assert.equal(h.get('channels-file').disabled,true);release(roster.bytes);await pending;assert.equal(h.get('download').disabled,false);
 database.records.set('dimension-channels',{name:'损坏.xlsx',bytes:new ArrayBuffer(0)});const restored=harness(database);await flush();assert.match(restored.get('channels-reference').textContent,/缓存恢复失败/);assert.equal(restored.get('channels-clear').hidden,false);await restored.get('channels-clear').onclick();assert.equal(database.records.has('dimension-channels'),false);
});

test('系列对比随采购和入库上传隐藏已对应行，移除来源恢复，汇总与固定历史保持完整',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const history=structuredClone(database.records.get('history'));
 const purchase=qty=>file('采购订单.xlsx',['采购日期','单据编号','供应商','物料编码','采购数量','事业部'],[['2026-11-15','CGDD001','甲供应商','001',qty,'全球招商部']]);
 const receipt=qty=>file('采购入库单.xlsx',['入库日期','订单单号','供应商','物料编码','实收数量'],[['2026-11-15','CGDD001','甲供应商','001',qty]]);
 const rowCount=()=>[...h.get('series-preview').innerHTML.matchAll(/<tbody>(.*?)<\/tbody>/gs)].flatMap(m=>[...m[1].matchAll(/<tr>/g)]).length;
 assert.equal(rowCount(),1);await h.upload('purchase',purchase(2));assert.equal(rowCount(),0);assert.match(h.get('series-filter-status').textContent,/已隐藏 1 条/);assert.match(h.get('preview').innerHTML,/<td>12<\/td>/);assert.deepEqual(structuredClone(database.records.get('history')),history);
 await h.get('purchase-clear').onclick();assert.equal(rowCount(),1);await h.upload('purchase',purchase(2.1));assert.equal(rowCount(),1,'显示2，原数2.1，仍保留');
 await h.uploadCurrent(8);await h.upload('receipt',receipt(2));assert.equal(rowCount(),0);assert.match(h.get('preview').innerHTML,/<td>8<\/td>/);
 await h.get('receipt-clear').onclick();assert.equal(rowCount(),1);await h.upload('receipt',file('错误入库.xlsx',['错误表头'],[[2]]));assert.equal(rowCount(),1);
 assert.equal(database.records.get('history').previous.result.rows[0][10].v,10);assert.equal(h.get('download').disabled,false);
});

test('商品维度缓存恢复、替换及移除同步两张表，采购和入库数量仍归入同一系列',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const history=structuredClone(database.records.get('history'));
 const product=series=>file('商品维度.xlsx',['物料编码','销售系列','SKU','金蝶名称'],[['001',series,'TEST-1','样品一']]);
 await h.upload('product',product('映射一'));assert.match(h.get('series-preview').innerHTML,/<th>系列<\/th><th>物料编码<\/th><th>SKU<\/th><th>名称<\/th>/);
 assert.match(h.get('series-preview').innerHTML,/<td>映射一<\/td><td>001<\/td><td>TEST-1<\/td><td>样品一<\/td>/);
 const restored=harness(database);await flush();
 assert.match(restored.get('product-reference').textContent,/缓存恢复/);assert.match(restored.get('preview').innerHTML,/映射一/);
 await restored.upload('product',product('映射二'));await restored.upload('product',file('错误表.xlsx',['SKU'],[['001']]));
 assert.match(restored.get('product-reference').textContent,/新文件未保存/);assert.match(restored.get('series-preview').innerHTML,/映射二/);
 await restored.upload('purchase',file('采购订单.xlsx',['采购日期','单据编号','供应商','物料编码','采购数量','事业部','系列'],[['2026-11-15','CGDD001','甲供应商','001',5,'全球招商部','A']]));
 await restored.upload('receipt',file('采购入库单.xlsx',['入库日期','订单单号','供应商','物料编码','实收数量','系列'],[['2026-11-15','CGDD001','甲供应商','001',3,'A']]));
 assert.match(restored.get('series-preview').innerHTML,/<td>5<\/td><td>3<\/td>/);
 await restored.get('product-clear').onclick();assert.equal(database.records.has('dimension-product'),false);
 assert.match(restored.get('preview').innerHTML,/<td>A<\/td>/);assert.match(restored.get('series-preview').innerHTML,/<td>A<\/td>/);
 assert.deepEqual(structuredClone(database.records.get('history')),history);
});

test('正差异被新增采购抵消后不再显示，未交付持平仍展示单据差异，替换和刷新清除旧值',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(160);
 const notice=(qty,day='2026-11-19')=>file('收料通知.xlsx',['单据编号','源单单号','供应商','物料编码','日期','通知数量','已入库数量'],[['SL01','CGDD001','甲供应商','001',day,qty,60]]);
 const html=()=>h.get('series-preview').innerHTML;
 await h.upload('purchase',file('采购.xlsx',['采购日期','单据编号','供应商','物料编码','采购数量','事业部'],[['2026-11-13','CGDD001','甲供应商','001',150,'全球招商部']]));
 await h.upload('receipt',file('入库.xlsx',['入库日期','订单单号','供应商','物料编码','实收数量'],[['2026-11-19','CGDD001','甲供应商','001',60]]));
 assert.match(html(),/<tbody><\/tbody>/,'采购数量已解释未交付差异');
 await h.upload('notice',notice(100));assert.match(html(),/<tbody><\/tbody>/,'单据差异不再恢复已抵消的正差异');
 await h.uploadCurrent(11);
 await h.upload('notice',file('收料通知单.xlsx',['收料日期','订单单号','供应商','物料编码','交货数量','已入库数量'],[['2026-11-19','CGDD001','甲供应商','001',100,60]]));
 assert.match(html(),/<tbody><tr><td>徐英<\/td>/);
 assert.match(html(),/<td>150<\/td><td>60<\/td><td>100<\/td><td>-10<\/td>/);
 await h.uploadCurrent(10);assert.match(html(),/<td>0<\/td><td>150<\/td><td>60<\/td><td>100<\/td><td>-10<\/td>/,'未交付数量持平仍展示单据差异');
 await h.upload('notice',notice(90));assert.match(html(),/<tbody><\/tbody>/,'单据平衡、未交付持平');
 await h.upload('notice',notice(100,'2026-11-20'));assert.match(html(),/<td>60<\/td><td>0<\/td><td>90<\/td>/,'期间外不计数');
 await h.uploadCurrent(11);await h.upload('notice',notice('未定'));assert.match(html(),/<td>60<\/td><td>待核对<\/td><td>待核对<\/td>/);
 assert.match(h.get('review-preview').innerHTML,/收料通知.xlsx \/ 维度!F2/);assert.match(h.get('review-preview').innerHTML,/通知数量/);
 await h.upload('notice',file('错表.xlsx',['实收数量'],[[100]]));assert.match(h.get('notice-reference').textContent,/读取失败/);
 assert.match(html(),/<td>收料通知单待核对<\/td><td>待核对<\/td>/);
 await h.get('notice-clear').onclick();assert.match(html(),/<td>未上传收料通知单<\/td><td>未上传收料通知单<\/td>/);
 await h.upload('notice',notice(0));const restored=harness(database);await flush();assert.match(restored.get('series-preview').innerHTML,/<td>未上传收料通知单<\/td>/);
});

test('上期20、本期0时，入库或收料单独、合计抵消都隐藏，部分抵消仍显示',async()=>{
 const h=harness(db());await flush();await h.uploadCurrent(20);await h.uploadCurrent(0);
 const upload=(kind,qty)=>h.upload(kind,file(kind+'.xlsx',[kind==='receipt'?'入库日期':'收料日期','订单单号','供应商','物料编码',kind==='receipt'?'实收数量':'交货数量'],[['2026-11-19','CGDD001','甲供应商','001',qty]]));
 await h.upload('purchase',file('采购.xlsx',['采购日期','单据编号','供应商','物料编码','采购数量','事业部'],[['2026-11-13','CGDD001','甲供应商','001',0,'全球招商部']]));
 for(const [receipt,notice,hidden] of [[20,0,true],[0,20,true],[20,20,true],[10,10,true],[10,9,false],[10,11,false]]){
  await upload('receipt',receipt);await upload('notice',notice);
  assert.equal(h.get('series-preview').innerHTML.includes('<tbody></tbody>'),hidden);
 }
 await h.upload('notice',file('订单不符.xlsx',['收料日期','订单单号','供应商','物料编码','交货数量'],[['2026-11-19','CGDD002','甲供应商','001',10]]));
 assert.match(h.get('series-preview').innerHTML,/<td>-20<\/td><td>0<\/td><td>10<\/td><td>0<\/td>/,'同供应商物料的其他订单不能抵消差异');
 assert.match(h.get('notice-issues').innerHTML,/CGDD002.*未计入收料数量/);
});

test('花名册未知部门须分别确认本期与上期，下载不绕过校验，不污染历史或新文件',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const before=structuredClone(database.records.get('history'));
 const roster=department=>file('花名册.xlsx',['姓名','一级部门'],[['员工甲',department]]);
 await h.upload('roster',roster('未识别部门'));
 const items=h.get('division-items'),download=h.get('download');
 const select=(review,value)=>items.onchange({target:{dataset:{review},value}});
 assert.match(items.innerHTML,/本期.*徐英 第 2 行.*未识别部门.*上期/);
 assert.equal(download.disabled,true);assert.equal(h.get('replace-previous').disabled,false);
 select(0,'国内事业部');assert.equal(download.disabled,true);
 select(1,'自定义');assert.equal(download.disabled,true);
 select(1,'品牌市场部');assert.equal(download.disabled,false);
 assert.match(h.get('preview').innerHTML,/国内事业部/);
 assert.match(h.get('series-preview').innerHTML,/品牌市场部/);
 assert.deepEqual(structuredClone(database.records.get('history')),before);
 select(0,'');assert.equal(download.disabled,true);
 select(0,'全球招商事业部');assert.equal(download.disabled,false);
 await h.uploadCurrent(15);assert.equal(download.disabled,true);
 await h.upload('roster',roster('DME BU'));assert.equal(download.disabled,false);
 assert.match(h.get('preview').innerHTML,/全球招商事业部/);
 assert.equal(h.get('division-confirmation').hidden,true);
});

test('两期渠道未补齐前禁止下载，选渠道、换事业部和重新读渠道表都按当前行生效',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const history=database.records.get('history'),multi='海外事业一部*多渠道部',us='海外事业一部*美洲部';
 for(const {result} of [history.current,history.previous]){
  result.rows[0][1].v='海外事业一部';result.rows[0][2].v='/';
 }
 history.current.result.rows[0][1].v='/';
 const before=structuredClone(history),page=harness(database);await flush();
 const items=page.get('division-items'),download=page.get('download');
 const choose=(review,field,value)=>items.onchange({target:{dataset:{review,field},value}});
 assert.equal(download.disabled,true);
 choose(0,'division','海外事业一部');
 assert.equal((items.innerHTML.match(/data-field="channel"/g)||[]).length,2);
 choose(0,'channel',us);choose(1,'channel','未识别渠道');assert.equal(download.disabled,true);
 choose(1,'channel',multi);assert.equal(download.disabled,false);
 assert.match(page.get('preview').innerHTML,/海外事业一部\*美洲部/);
 assert.match(page.get('series-preview').innerHTML,/海外事业一部\*多渠道部/);
 choose(0,'division','国内事业部');assert.equal(download.disabled,false);
 assert.match(page.get('preview').innerHTML,/国内事业部<\/td><td>国内事业部/);
 choose(0,'division','海外事业一部');assert.equal(download.disabled,true);
 await page.upload('channels',file('渠道.xlsx',['运营','销售分渠道','事业部'],[['员工甲',multi,'海外事业一部']]));
 assert.equal(download.disabled,false);assert.match(page.get('preview').innerHTML,/海外事业一部\*多渠道部/);
 await page.get('channels-clear').onclick();assert.equal(download.disabled,true);
 assert.deepEqual(structuredClone(database.records.get('history')),before);
});

test('本期及固定上期的旧缓存排除空行，不产生虚假事业部提示，也不改原来源和历史',async()=>{
 const database=db(),h=harness(database);await flush();await h.uploadCurrent(10);await h.uploadCurrent(12);
 const history=database.records.get('history');
 for(const {result} of [history.current,history.previous]){
  result.rows.push(C.COLUMNS.map(key=>({t:'s',v:key==='采购下单人'?'徐英':key==='OA备货单号'?'无':''})));
  result.sources.push({sheet:'徐英',row:209});result.counts[0].count++;
 }
 const before=structuredClone(history),restored=harness(database);await flush();
 const filtered=await restored.cache.get();
 for(const {result} of [filtered.current,filtered.previous]){
  assert.equal(result.rows.length,1);assert.equal(result.counts[0].count,1);
  assert.equal(result.sources[0].row,2);
 }
 assert.equal(restored.get('division-confirmation').hidden,true);
 assert.equal(restored.get('download').disabled,false);
 assert.match(restored.get('file-reference').textContent,/共 1 条/);
 assert.deepEqual(structuredClone(database.records.get('history')),before);
 const book=X.utils.book_new();
 for(const name of C.SHEETS)X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([C.COLUMNS,[name]]),name);
 const bytes=X.write(book,{type:'array',bookType:'xlsx'});
 restored.get('file').files=[{name:'空白模板.xlsx',size:bytes.byteLength,arrayBuffer:async()=>bytes}];
 await restored.get('file').onchange();
 assert.equal(restored.get('download').disabled,true);
 assert.match(restored.get('file-reference').textContent,/没有可合并的数据/);
 assert.deepEqual(structuredClone(database.records.get('history')),before);
});
