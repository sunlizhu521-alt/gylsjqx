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
  const ctx = vm.createContext({ContractCore:{text:v=>String(v??'')}, XLSX:X, JSZip:Zip, crypto,
    window:{}, ArrayBuffer, Uint8Array, URL, location:{href:'https://example.test/contract.html'},
    document:{addEventListener(){},getElementById:element}});
  const source = fs.readFileSync(require.resolve('../contract-tool.js'),'utf8').replace(/\}\)\(\);\s*$/, `
    // Exercise real upload/validation logic; rendering is not part of this unit test.
    invalidateOutput = updateAll = restoreMapping = updateAutomaticOutputName = () => {};
    analyzeOrder = () => { state.order = {rows:[],headers:[]}; };
    parseXlsx = () => {};
    window.api = {loadOrder, loadTemplate, parsePdfDocument, state, uploadsPending};
  })();`);
  vm.runInContext(source,ctx);
  return {...ctx.window.api, element};
}
function bytes() { const b=X.utils.book_new(); X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['编码'],['001']]),'明细'); return X.write(b,{type:'array',bookType:'xlsx'}); }
const file = (name, data) => ({name,size:1024,arrayBuffer:()=>Promise.resolve(data)});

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
