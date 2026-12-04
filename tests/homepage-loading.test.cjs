const test=require('node:test'), assert=require('node:assert/strict'), fs=require('node:fs'), vm=require('node:vm');
const flush=()=>new Promise(resolve=>setImmediate(resolve));
function harness(){
  const elements=new Map(), scripts=[], requests=[], mounts=[];
  const get=id=>{if(!elements.has(id))elements.set(id,{textContent:'',append(node){this.child=node;}});return elements.get(id);};
  const context=vm.createContext({URL,localStorage:{setItem(){}},document:{
    scripts,addEventListener(){},getElementById:get,querySelectorAll:()=>[],
    createElement:()=>({dataset:{},remove(){scripts.splice(scripts.indexOf(this),1);}}),
    head:{append(script){scripts.push(script);requests.push(script);}}
  }});
  context.window=context;
  vm.runInContext(fs.readFileSync(require.resolve('../app-merge19.js'),'utf8')+`
    mountEmbeddedTool = () => {};
    window.api={loadPaymentTool,switchTool,mountPaymentTool};`,context);
  async function finish(){
    for(let i=0;i<7;i++){
      const next=scripts.find(script=>!script.dataset.loaded);
      assert(next,'存在待加载依赖');
      if(next.src.split('?')[0]==='payment-tool.js')context.PaymentTool={mount:panel=>mounts.push(panel)};
      next.onload();await flush();
      if(context.PaymentTool)break;
    }
  }
  return {...context.api,scripts,requests,mounts,get,finish};
}
test('首页不预加载付款库；重复进入共享加载，切走不挂载，返回后复用依赖',async()=>{
  const html=fs.readFileSync(require.resolve('../index.html'),'utf8');
  assert.doesNotMatch(html,/<script[^>]+(?:vendor\/|payment-)/);
  const h=harness();await h.switchTool('funds');assert.equal(h.requests.length,0);
  const first=h.switchTool('payment');const shared=h.loadPaymentTool();
  assert.equal(h.loadPaymentTool(),shared);assert.equal(h.requests.length,1);
  await h.switchTool('contract');await h.finish();await first;
  assert.equal(h.mounts.length,0);assert.equal(h.requests.length,7);
  assert(h.requests.filter(s=>s.src.startsWith('payment-')).every(s=>s.src.includes('?v=')),'付款脚本使用版本参数，避免复用旧版模板解析代码');
  await h.switchTool('payment');assert.equal(h.mounts.length,1);assert.equal(h.requests.length,7);
  await h.switchTool('funds');await h.switchTool('payment');assert.equal(h.requests.length,7);
});
test('依赖失败显示重试入口，重试不重载已成功的依赖',async()=>{
  const h=harness(),pending=h.switchTool('payment');h.scripts[0].onload();await flush();
  h.scripts[1].onerror();await pending;
  assert.match(h.get('toolPanel').textContent,/加载失败/);
  const retry=h.get('toolPanel').child.onclick();await h.finish();await retry;
  assert.equal(h.mounts.length,1);
  assert.equal(h.requests.filter(s=>s.src==='vendor/xlsx.full.min.js').length,1);
  assert.equal(h.requests.filter(s=>s.src==='vendor/jszip.min.js').length,2);
});
