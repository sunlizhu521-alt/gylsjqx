const test = require('node:test'), assert = require('node:assert/strict');
const fs = require('node:fs'), vm = require('node:vm');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const deferred = () => { let resolve, reject; const promise = new Promise((a,b) => {resolve=a;reject=b;}); return {promise,resolve,reject}; };
const flush = () => new Promise(resolve => setImmediate(resolve));
function harness(crypto = require('node:crypto').webcrypto) {
  const elements = new Map();
  const element = id => {
    if (!elements.has(id)) elements.set(id, {value:'', disabled:false, classList:{add(){},remove(){}}});
    return elements.get(id);
  };
  const ctx = vm.createContext({ContractCore:require('../contract-core.js'), XLSX:X, JSZip:Zip, crypto,
    localStorage: {getItem:()=>null},
    window:{}, ArrayBuffer, Uint8Array, URL, location:{href:'https://example.test/contract.html'},
    document:{addEventListener(){},getElementById:element}});
  const source = fs.readFileSync(require.resolve('../contract-tool.js'),'utf8').replace(/\}\)\(\);\s*$/, `
    // Exercise real upload/validation logic; rendering is not part of this unit test.
    invalidateOutput = updateAll = updateAutomaticOutputName = () => {};
    analyzeOrder = () => { state.order = {rows:[],headers:[]}; };
    parseXlsx = () => {};
    window.api = {loadOrder, loadTemplate, parsePdfDocument, state, uploadsPending, analyzeOrderSection,
      ensureBusinessMappings, detailValue, mappingPayload, restoreMapping, localStorage,
      prepareOrderDetails, remarkPlan, contractTotals, resolveMapping, templateValue, buildExcelModel, deliveryDateForTemplate};
  })();`);
  vm.runInContext(source,ctx);
  return {...ctx.window.api, element};
}
function bytes() { const b=X.utils.book_new(); X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['编码'],['001']]),'明细'); return X.write(b,{type:'array',bookType:'xlsx'}); }
const file = (name, data) => ({name,size:1024,arrayBuffer:()=>Promise.resolve(data)});

test('合同仅对有日期格式的交货时间写入日期值，保留无效日期及交期说明', () => {
  const { state, deliveryDateForTemplate } = harness();
  state.templateSheet = '合同';
  state.templateBook = { Sheets: { 合同: { H14: { z: 'yyyy-mm-dd' }, J8: { z: '@' } } } };
  assert.equal(deliveryDateForTemplate('H14', '2027/1/23'), 46410);
  assert.equal(deliveryDateForTemplate('J8', '2027/1/23'), '2027/1/23');
  for (const date of ['', '2027-02-29', '详见备注', '2027/1/23、2027/1/25']) assert.equal(deliveryDateForTemplate('H14', date), date);
  state.templateBook.Workbook = { WBProps: { date1904: true } };
  assert.equal(deliveryDateForTemplate('H14', '2027年1月23日'), 46410 - 1462);
});

test('长合同按实际内容和合并区域识别，保留零、无缓存公式及填写位置，忽略远处空格式', () => {
  const h=harness(), {state}=h;
  const sheet={'!ref':'A1:XFD1048576', A1:{v:'采购合同'}, G110:{v:'年   月   日'}, XFD1048576:{t:'z',s:1},
    '!merges':[X.utils.decode_range('G110:J110')]};
  state.templateSheet='采购合同';
  state.templateBook={Sheets:{采购合同:sheet}};
  h.buildExcelModel();
  assert.equal(state.templateModel.rows[109].cells[6].value,'年   月   日');
  assert.equal(state.templateModel.columns,11);
  assert.equal(sheet['!ref'],'A1:XFD1048576');
  sheet.AO111={v:0}; sheet.A112={f:'SUM(AO111)'};
  h.buildExcelModel();
  assert.equal(state.templateModel.rows[110].cells[40].value,'0');
  assert.equal(state.templateModel.rows.length,113);
  sheet.J10000={v:'有效内容'};
  assert.throws(()=>h.buildExcelModel(),/采购合同.*40,000/);
});

test('甲方名称只写入明确位置，保护地址、签署时间和盖章栏', () => {
  const h=harness(), {state}=h;
  state.order={headers:['物料编码'],rows:[{物料编码:'M1'}],buyer:'测试采购公司'};
  const rows=[['甲方公司名称：旧公司','乙方公司名称：原供应商公司'],['采购方（甲方）','地址'],['甲方（盖章）：',''],['甲方签署日期',''],['序号','物料编码'],['1','']].map((values,i)=>({
    rowKey:'x:'+i,cells:values.map((value,cellIndex)=>({id:i+'-'+cellIndex,rowKey:'x:'+i,cellIndex,value})),
  }));
  state.templateModel={type:'xlsx',rows,targets:rows.flatMap(r=>r.cells)};
  state.templateType='xlsx'; state.fingerprint='test';
  h.ensureBusinessMappings();
  const mapping=state.mappings['0-0'];
  assert.equal(h.templateValue(mapping,h.resolveMapping(mapping)),'甲方公司名称：测试采购公司');
  assert.equal(state.mappings['1-1'],undefined);
  assert.equal(state.mappings['2-1'],undefined);
  assert.equal(state.mappings['3-1'].businessKey,'signDate');
  state.order.buyer='';
  h.ensureBusinessMappings();
  assert.equal(state.mappings['0-0'],undefined);
});

test('金蝶明细默认使用备货 OA 号作为备注，单位默认 /，兼容旧缓存及手动选择采购单位', () => {
  const C=require('../contract-core.js'), h=harness(), {state}=h;
  const list=C.purchaseOrderList([
    ['单据编号','OA备货流程号','物料编码','采购单位','采购数量','含税单价','交货日期','备注'],
    ['PO1','OA1','M1','箱',2,3.75,'2026/12/10 00:00:00','说明'],
    ['PO1','OA1','M2','个',1,4,'2026/12/11 00:00:00','说明'],
    ['PO2','','M3','件',1,9,'2026/12/12 00:00:00','说明'],
  ]);
  state.order=h.prepareOrderDetails(C.selectPurchaseOrders(list,new Set(['PO1','PO2'])));
  const rows=[['序号','物料编码','单位','备注'],['1','','件','示例']].map((values,i)=>({
    rowKey:'x:'+i,cells:values.map((value,cellIndex)=>({id:i+'-'+cellIndex,rowKey:'x:'+i,cellIndex,value})),
  }));
  state.templateModel={type:'xlsx',rows,targets:rows.flatMap(r=>r.cells)};
  state.templateType='xlsx'; state.fingerprint='test';
  const old={...h.mappingPayload(),version:3,fieldSelections:{unit:'采购单位',remark:'@slash'}};
  h.localStorage.getItem=()=>JSON.stringify(old);
  h.restoreMapping(); h.ensureBusinessMappings();
  assert.equal(state.fieldSelections.remark,'OA备货流程号');
  assert.equal(state.fieldSelections.unit,'@slash');
  assert.equal(state.fieldStrategies.deliveryTime,'merge');
  assert.equal(h.contractTotals().lower,'20.50');
  const plan=h.remarkPlan(state.order.rows,Object.entries(state.mappings));
  assert.equal(plan.id,'1-3');
  assert.deepEqual(Array.from(plan.markers),['restart','continue']);
  assert.equal(h.detailValue(state.mappings['1-3'],state.order.rows[2],2),'/');
  state.fieldSelections.unit='采购单位'; state.fieldSelections.remark='备注'; h.ensureBusinessMappings();
  assert.equal(h.detailValue(state.mappings['1-2'],state.order.rows[0],0),'箱');
  const manual=h.remarkPlan(state.order.rows,Object.entries(state.mappings));
  assert.deepEqual(Array.from(manual.markers),['restart','continue','continue']);
  state.fieldSelections.remark='@slash'; h.ensureBusinessMappings();
  assert.equal(h.remarkPlan(state.order.rows,Object.entries(state.mappings)),null);
});

test('无备货 OA 时备注默认逐行填 /，不影响从订单备注提取交货时间，手选来源后可恢复', () => {
  const h = harness(), {state} = h;
  state.order = h.analyzeOrderSection([
    ['序号','物料编码','物料名称','数量','备注'],
    [1,'M1','甲',2,'2026/12/10 23:59:59'],
    [2,'M2','乙',3,'2026/12/12 00:00:00'],
    ['交货时间','详见备注'],
  ],[],0,100);
  const rows = [['序号','物料编码','备注'],['1','','模板示例']].map((values,i)=>({
    rowKey:'x:'+i, cells:values.map((value,cellIndex)=>({id:i+'-'+cellIndex,rowKey:'x:'+i,cellIndex,value})),
  }));
  state.templateModel = {type:'xlsx',rows,targets:rows.flatMap(r=>r.cells)};
  state.templateType = 'xlsx'; state.fingerprint = 'test';
  const remarks = () => {
    h.ensureBusinessMappings();
    return Array.from(state.order.rows,(r,i)=>h.detailValue(state.mappings['1-2'],r,i));
  };
  assert.deepEqual(remarks(),['/','/']);
  assert.equal(state.fieldSelections.deliveryTime,'备注');
  assert.equal(state.fieldStrategies.deliveryTime,'merge');
  const old = {...h.mappingPayload(),version:2,fieldSelections:{remark:'备注',materialCode:'物料名称'}};
  h.localStorage.getItem=()=>JSON.stringify(old);
  h.restoreMapping();
  assert.deepEqual(remarks(),['/','/']);
  assert.equal(state.fieldSelections.materialCode,'物料名称');
  state.fieldSelections.remark='备注';
  const saved=JSON.stringify(h.mappingPayload());
  h.localStorage.getItem=()=>saved;
  h.restoreMapping();
  assert.deepEqual(remarks(),['2026/12/10','2026/12/12']);
  assert.equal(h.detailValue(state.mappings['1-2'],{备注:0},0),'0');
  assert.equal(h.detailValue(state.mappings['1-2'],{备注:'  '},0),'/');
});

for (const kind of ['Order','Template']) for (const failure of [false,true]) test(`${kind}: 最后选择优先，旧文件${failure?'失败':'成功'}不能覆盖新文件`, async () => {
  const h=harness(), slow=deferred(), old=h['load'+kind](file('旧.xlsx',slow.promise));
  assert.equal(h.element('generateContract').disabled,true);
  await h['load'+kind](file('新.xlsx',bytes()));
  failure ? slow.reject(Error('旧文件失败')) : slow.resolve(bytes());
  await old;
  const key=kind.toLowerCase();
  assert.equal(h.state[key+'File'].name,'新.xlsx');
  assert.equal(h.element(key+'FileName').textContent,'新.xlsx');
  assert.equal(h.uploadsPending[key],false);
  assert.doesNotMatch(h.element('contractStatus').textContent,/旧文件失败/);
});

test('模板已进入异步指纹计算后替换，旧模板的特征和内容仍不能提交', async () => {
  const first=deferred(), seen=deferred(); let calls=0;
  const h=harness({subtle:{digest:async (...args)=>{if(++calls===1){seen.resolve();return first.promise;}return require('node:crypto').webcrypto.subtle.digest(...args);}}});
  const zip=await Zip.loadAsync(bytes());zip.file('xl/drawings/drawing1.xml','<drawing/>');
  const old=h.loadTemplate(file('旧带图.xlsx',await zip.generateAsync({type:'arraybuffer'})));
  await seen.promise; await h.loadTemplate(file('新.xlsx',bytes()));
  first.resolve(new Uint8Array(32).buffer); await old;
  assert.equal(h.state.templateFile.name,'新.xlsx');
  assert.equal(h.state.templateFeatures.length,0);
  assert.doesNotMatch(h.element('contractStatus').textContent,/图形/);
});

test('生成期间忽略新上传；当前失败不会遗留 pending 状态', async () => {
  const h=harness(); h.state.busy=true;
  await h.loadOrder(file('忽略.xlsx',bytes())); await h.loadTemplate(file('忽略.xlsx',bytes()));
  assert.equal(h.state.orderFile,null); assert.equal(h.state.templateFile,null);
  h.state.busy=false; await h.loadOrder(file('坏.xlsx',new ArrayBuffer(0))); await flush();
  assert.equal(h.uploadsPending.order,false); assert.equal(h.element('generateContract').disabled,true);
});

test('PDF 解析和重试均关闭 eval，并保留资源路径', async () => {
  const calls=[], doc={}; const h=harness();
  const result=await h.parsePdfDocument({getDocument:options=>{calls.push(options);return {promise:calls.length===1?Promise.reject(Error('retry')):Promise.resolve(doc),destroy:async()=>{}};}},new ArrayBuffer(1));
  assert.equal(result.document,doc); assert.equal(calls.length,2);
  for(const options of calls){assert.equal(options.isEvalSupported,false);assert.match(options.cMapUrl,/vendor\/pdfjs-cmaps\/$/);}
});
