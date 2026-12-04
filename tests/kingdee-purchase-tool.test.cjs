const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function deferred(){let resolve,reject;const promise=new Promise((yes,no)=>{resolve=yes;reject=no;});return {promise,resolve,reject};}
const flush=async()=>{for(let i=0;i<16;i++)await new Promise(resolve=>setImmediate(resolve));};
const encode=value=>Buffer.from(JSON.stringify(value));
const file=(name,payload={},extra={})=>({name,size:100,arrayBuffer:async()=>encode(payload),...extra});
function database(seed={}){
  const records=new Map(Object.entries(seed)),operations=[];
  let fail=false,held=null;
  return {records,operations,setFail:value=>{fail=value;},holdNext:(operation,key)=>{const task=deferred();held={operation,key,task};return task;},open(){
    const request={};
    setImmediate(()=>{
      if(fail){request.error=Error('存储不可用');request.onerror?.();return;}
      request.result={close(){},transaction(_store,mode){
        const tx={};
        tx.objectStore=()=>Object.fromEntries(['get','put','delete'].map(operation=>[operation,(a,b)=>{
          const key=operation==='put'?b:a,req={};operations.push({operation,key,mode});
          const pause=held && held.operation===operation && held.key===key ? held.task : null;if(pause)held=null;
          setImmediate(async()=>{
            if(pause)await pause.promise;
            if(operation==='put')records.set(key,a);
            if(operation==='delete')records.delete(key);
            req.result=operation==='get'?records.get(key):undefined;
            req.onsuccess?.();tx.oncomplete?.();
          });return req;
        }]));return tx;
      }};request.onsuccess?.();
    });return request;
  }};
}
function localStore(){
 const values=new Map();let failed=false;
 return {values,setFail:v=>{failed=v;},getItem:key=>{if(failed)throw Error('localStorage不可用');return values.get(key)??null;},setItem:(key,value)=>{if(failed)throw Error('localStorage不可用');values.set(key,value);},removeItem:key=>{if(failed)throw Error('localStorage不可用');values.delete(key);}};
}
function harness(options={}){
  const nodes=new Map(),downloads=[],exports=[],builds=[],reads=[];
  class Element{
    constructor(tag='div'){this.tagName=tag.toUpperCase();this.listeners={};this.children=[];this.value='';this.files=[];this.disabled=false;this.hidden=false;this.open=false;this._text='';this._html='';}
    set textContent(v){this._text=String(v);this.children=[];} get textContent(){return this._text+this.children.map(c=>c.textContent).join('');}
    set innerHTML(v){this._html=String(v);this.children=[];this._text='';}get innerHTML(){return this._html;}
    contains(node){return this===node || this.children.some(child=>child.contains(node));}
    append(...items){this.children.push(...items);}replaceChildren(...items){this.children=items;this._text='';this._html='';}
    addEventListener(type,fn){(this.listeners[type]||=[]).push(fn);}async dispatch(type,target=this){for(const fn of this.listeners[type]||[])await fn({target});}
    click(){if(this.disabled)return Promise.resolve();if(this.tagName==='A')downloads.push(this.download);return this.dispatch('click');}remove(){}
  }
  const html=fs.readFileSync(require.resolve('../kingdee-purchase.html'),'utf8');
  for(const m of html.matchAll(/\bid="([^"]+)"/g))nodes.set(m[1],new Element());
  const doc=Object.assign(new Element('document'),{getElementById:id=>{assert(nodes.has(id),id);return nodes.get(id);},createElement:tag=>new Element(tag),body:new Element('body')});
  const parentDoc=Object.assign(new Element('document'),{createElement:tag=>new Element(tag),body:new Element('body')});
  for(const [name,field] of [['month','reportMonth'],['order','orderStatus'],['creatorGroup','orderCreatorGroup'],['creator','orderCreator'],['supplierGroup','supplierGroup'],['productGroup','productGroup'],['receipt','receiptStatus'],['warehouse','warehouseType']]){
    nodes.get(name+'Filter').append(nodes.get(name+'Summary'),nodes.get(field));
    nodes.get(field).append(nodes.get(name+'All'),nodes.get(name+'None'),nodes.get(name+'Choices'));
  }
  const core={
    HEADERS:require('../kingdee-purchase-core.js').HEADERS,
    DEFAULT_FULFILLMENT_CREATORS:require('../kingdee-purchase-core.js').DEFAULT_FULFILLMENT_CREATORS,
    DEFAULT_INTERNAL_SUPPLIERS:require('../kingdee-purchase-core.js').DEFAULT_INTERNAL_SUPPLIERS,
    previousMonth:()=> '2026-11',filename:require('../kingdee-purchase-core.js').filename,
    readBook:async bytes=>JSON.parse(Buffer.from(bytes).toString()),
    readSource:(book,kind,filename)=>{reads.push({kind,filename});if(book.bad)throw Error('缺少表头');return {kind,filename,rows:book.rows||[{name:book.name||kind,quantity:book.quantity??12,date:book.date||'2026-10-31'}],errors:book.errors||[],warnings:book.warnings||[]};},
    build:(sources,settings)=>{
      builds.push({sources,settings:JSON.parse(JSON.stringify(settings))});
      const rows=sources.orders.rows.map(row=>['李奇','事业部','运营','采购组织甲','供应商甲','CGDD0001','2026-10-31','0001','SKU',row.name,row.quantity,0,row.quantity]);
      const warehouseTypes=['材料仓','配件仓','未匹配仓库'];
      const receiptRows=warehouseTypes.filter(type=>settings.warehouseTypes==null || settings.warehouseTypes.includes(type)).map(type=>['李奇','事业部','运营','采购组织甲','供应商甲','CGDD0001','CGRK0001','2026-11-19','0001','SKU',sources.receipts.rows[0].name,type,'仓库甲',3,1]);
      return {month:settings.months[0],months:settings.months,orders:{rows},receipts:{rows:receiptRows},deliveries:{rows:[]},errors:Object.values(sources).flatMap(s=>s.errors),warnings:Object.values(sources).flatMap(s=>s.warnings),stats:{orderCount:rows.length,receiptCount:receiptRows.length,purchaseQty:rows.reduce((n,r)=>n+r[10],0),deliveredQty:0,remainingQty:0,purchaseReceiptQty:receiptRows.length*3,internalReceiptQty:receiptRows.length,receiptQty:receiptRows.length*4},filters:{productGroups:sources.products?['成品','配件','待核对']:[],supplierGroups:['内部交易供应商','非内部交易供应商','（空白）'],orderCreatorGroups:['采购履约','非采购履约','（空白）','待核对'],orderCreators:['李奇','徐英','（空白）'],orderStatuses:['已审核','创建','（空白）'],receiptStatuses:['已审核','审核中'],warehouseTypes}};
    },...options.core
  };
  const db=options.db||database(),storage=options.storage||localStore();
  const window={KingdeePurchaseCore:core,KingdeePurchaseExport:async result=>{exports.push(JSON.parse(JSON.stringify(result)));if(options.exportError)throw Error(options.exportError);return new Uint8Array([1]);},XLSX:{},JSZip:{},indexedDB:db,localStorage:storage};
  if(options.parentMode==='same-origin')window.parent={document:parentDoc};
  if(options.parentMode==='cross-origin')window.parent=Object.defineProperty({},'document',{get(){throw Error('SecurityError: cross-origin frame');}});
  function Option(text,value){const e=new Element('option');e.textContent=text;e.value=value;return e;}
  vm.runInNewContext(fs.readFileSync(require.resolve('../kingdee-purchase-tool.js'),'utf8'),{window,document:doc,Option,Date,Intl,Blob,console,URL:{createObjectURL:()=> 'blob:test',revokeObjectURL(){}},setTimeout:fn=>{fn();return 1;}},{filename:'kingdee-purchase-tool.js'});
  const get=id=>nodes.get(id);
  const filterInputs=name=>get(name+'Choices').children.flatMap(label=>label.children.filter(child=>child.tagName==='INPUT'));
  const warehouseInputs=()=>filterInputs('warehouse');
  const check=async(name,value,checked)=>{const input=filterInputs(name).find(node=>node.value===value);assert(input,'筛选选项不存在：'+value);input.checked=checked;await get({month:'reportMonth',order:'orderStatus',creatorGroup:'orderCreatorGroup',creator:'orderCreator',supplierGroup:'supplierGroup',productGroup:'productGroup',receipt:'receiptStatus',warehouse:'warehouseType'}[name]).dispatch('change',input);};
  const select=async(name,values)=>{await get(name+'None').click();for(const value of values)await check(name,value,true);};
  return {get,db,storage,downloads,exports,builds,reads,doc,parentDoc,warehouseInputs,filterInputs,check,select,
    checkWarehouse:(value,checked)=>check('warehouse',value,checked),
    upload:async(kind,f)=>{get(kind+'File').files=[f];await get(kind+'File').dispatch('change');},
    change:async(id,v)=>{get(id).value=v;await get(id).dispatch('change');}
  };
}
async function fill(h){await flush();for(const kind of ['division','orders','receipts','warehouses'])await h.upload(kind,file(kind+'.xlsx'));}

test('四槽齐备才生成三表，月份与状态筛选只重算，不重新读取文件',async()=>{
 const h=harness();await flush();assert.equal(h.get('monthSummary').textContent,'2026年11月');
 await h.upload('orders',file('订单.xlsx'));assert.equal(h.get('download').disabled,true);
 await h.upload('division',file('分工.xlsx'));await h.upload('receipts',file('入库.xlsx'));await h.upload('warehouses',file('仓库.xlsx'));
 assert.equal(h.get('download').disabled,false);assert.equal(h.get('result').hidden,false);
 const count=h.reads.length;
 await h.select('month',['2026-10']);await h.select('order',['创建']);await h.select('receipt',['审核中']);await h.get('warehouseNone').click();await h.checkWarehouse('未匹配仓库',true);
 assert.equal(h.reads.length,count);assert.deepEqual(h.builds.at(-1).settings,{months:['2026-10'],fulfillmentCreators:[...require('../kingdee-purchase-core.js').DEFAULT_FULFILLMENT_CREATORS],internalSuppliers:[...require('../kingdee-purchase-core.js').DEFAULT_INTERNAL_SUPPLIERS],orderStatuses:['创建'],orderCreatorGroups:['采购履约'],orderCreators:null,supplierGroups:['内部交易供应商'],productGroups:null,receiptStatuses:['审核中'],warehouseTypes:['未匹配仓库']});
 await h.get('download').click();assert.equal(h.downloads[0],'2026年10月金蝶采购订单和采购入库单.xlsx');assert.equal(h.exports[0].month,'2026-10');
 await h.get('monthNone').click();assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);
});

test('未上传商品维度时仅保存分工与仓库，重新打开恢复文件与引用时间；订单入库必须新上传',async()=>{
 const db=database(),h=harness({db});await fill(h);
 assert.deepEqual([...db.records.keys()].sort(),['division','warehouses']);
 assert.equal(db.operations.some(o=>['orders','receipts'].includes(o.key)),false);
 const division=db.records.get('division');assert.equal(division.filename,'division.xlsx');assert(division.bytes);assert(division.referenceTime);
 const reopened=harness({db});await flush();
 assert.match(reopened.get('divisionReference').textContent,/division.xlsx/);assert.match(reopened.get('divisionReference').textContent,/已从浏览器恢复/);assert.match(reopened.get('divisionReference').textContent,new RegExp(division.referenceTime));
 assert.equal(reopened.get('ordersReference').textContent,'尚未上传');assert.equal(reopened.get('receiptsReference').textContent,'尚未上传');assert.equal(reopened.get('download').disabled,true);
 await reopened.upload('orders',file('新订单.xlsx'));await reopened.upload('receipts',file('新入库.xlsx'));assert.equal(reopened.get('download').disabled,false);
});

test('移除维度同时清除缓存并禁用下载，重开不恢复；替换失败不复用旧缓存或旧结果',async()=>{
 const h=harness();await fill(h);await h.get('clear-division').click();assert.equal(h.db.records.has('division'),false);assert.equal(h.get('download').disabled,true);
 await h.upload('division',file('新分工.xlsx'));assert.equal(h.db.records.get('division').filename,'新分工.xlsx');
 await h.upload('division',file('错误.xlsx',{bad:true}));assert.equal(h.db.records.has('division'),false);assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);assert.match(h.get('issues').textContent,/错误.xlsx.*缺少表头/);
 const reopened=harness({db:h.db});await flush();assert.equal(reopened.get('divisionReference').textContent,'尚未上传');
});

test('替换慢上传使旧成功结果失效，旧文件不覆盖新结果或缓存',async()=>{
 const h=harness();await fill(h);const pending=deferred();
 const old=h.upload('division',file('旧文件.xlsx',{}, {arrayBuffer:()=>pending.promise}));
 assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);
 await h.upload('division',file('最新文件.xlsx',{name:'最新'}));pending.resolve(encode({name:'旧内容'}));await old;
 assert.equal(h.db.records.get('division').filename,'最新文件.xlsx');assert.equal(h.get('download').disabled,false);assert.equal(h.builds.at(-1).sources.division.rows[0].name,'最新');
});

test('慢缓存恢复不覆盖在恢复期间新上传的分工数据',async()=>{
 const pending=deferred(),started=deferred();
 const db=database({division:{filename:'旧缓存.xlsx',referenceTime:'2026/12/2 10:00',bytes:encode({slow:true})}});
 const h=harness({db,core:{readBook:async bytes=>{const value=JSON.parse(Buffer.from(bytes).toString());if(value.slow){started.resolve();await pending.promise;}return value;}}});
 await started.promise;await h.upload('division',file('最新.xlsx',{name:'新的分工'}));pending.resolve();await flush();
 await h.upload('orders',file('订单.xlsx'));await h.upload('receipts',file('入库.xlsx'));await h.upload('warehouses',file('仓库.xlsx'));
 assert.equal(h.builds.at(-1).sources.division.rows[0].name,'新的分工');assert.equal(db.records.get('division').filename,'最新.xlsx');assert.match(h.get('divisionReference').textContent,/最新.xlsx/);
});

test('移除使读取中的订单失效，读取失败清除旧结果，重传可恢复',async()=>{
 const h=harness();await fill(h);const pending=deferred();
 const reading=h.upload('orders',file('慢订单.xlsx',{}, {arrayBuffer:()=>pending.promise}));await h.get('clear-orders').click();pending.resolve(encode({name:'旧订单'}));await reading;
 assert.equal(h.get('ordersReference').textContent,'尚未上传');assert.equal(h.get('download').disabled,true);
 await h.upload('orders',file('坏订单.xlsx',{bad:true}));assert.match(h.get('issues').textContent,/坏订单.xlsx/);assert.equal(h.get('result').hidden,true);
 await h.upload('orders',file('有效订单.xlsx',{name:'有效记录'}));assert.equal(h.get('download').disabled,false);assert.match(h.get('ordersPreview').innerHTML,/有效记录/);
});

test('损坏缓存清除并提示；无法持久保存时本次有效文件仍可下载',async()=>{
 const db=database({division:{filename:'坏缓存.xlsx',referenceTime:'2026/12/1',bytes:encode({bad:true})}}),h=harness({db});await flush();
 assert.equal(db.records.has('division'),false);assert.match(h.get('issues').textContent,/缓存恢复失败/);assert.equal(h.get('download').disabled,true);
 db.setFail(true);for(const kind of ['division','orders','receipts','warehouses'])await h.upload(kind,file(kind+'.xlsx'));
 assert.equal(h.get('download').disabled,false);assert.match(h.get('issues').textContent,/未保存缓存/);
});

test('预览和提示均分页，完整结果传给导出；错误时禁止下载且导出失败可重试',async()=>{
 const h=harness({exportError:'导出测试异常'});await fill(h);
 await h.upload('orders',file('多行.xlsx',{rows:Array.from({length:101},(_,i)=>({name:'物料'+i,quantity:i})),warnings:Array.from({length:205},(_,i)=>'提示'+i)}));
 assert.equal(h.get('ordersPage').textContent,'第 1 / 2 页');assert.doesNotMatch(h.get('ordersPreview').innerHTML,/<td>物料100<\/td>/);await h.get('ordersNext').click();assert.match(h.get('ordersPreview').innerHTML,/<td>物料100<\/td>/);
 assert.equal(h.get('issues').children.length,100);assert.equal(h.get('issuesPage').textContent,'第 1 / 3 页');await h.get('issuesNext').click();assert.equal(h.get('issues').children[0].textContent,'提示100');
 await h.get('download').click();assert.equal(h.exports[0].orders.rows.length,101);assert.equal(h.downloads.length,0);assert.match(h.get('status').textContent,/导出测试异常/);assert.equal(h.get('download').disabled,false);
 await h.upload('orders',file('错误数量.xlsx',{errors:['来源!L2数量错误']}));assert.equal(h.get('download').disabled,true);assert.match(h.get('issues').textContent,/来源!L2数量错误/);
});

test('真实核心集成：四份Excel上传、日期和状态筛选、下载结果一致',async()=>{
 const X=require('../vendor/xlsx.full.min.js'),real=require('../kingdee-purchase-core.js');
 const workbook=rows=>{const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),'Sheet1');return X.write(b,{type:'array',bookType:'xlsx'});};
 const input=(name,rows)=>file(name,{}, {arrayBuffer:async()=>workbook(rows)});
 const h=harness({core:{...real,previousMonth:()=> '2026-11'}});await flush();
 await h.upload('division',input('分工.xlsx',[['正确物料编码','SKU'],['000123','型号甲']]));
 await h.upload('warehouses',input('仓库.xlsx',[['金蝶名称','仓库类型'],['仓库甲','采购&交易入库仓']]));
 const headers=['单据编号','采购日期','供应商','单据状态','关闭状态','业务关闭','物料编码','物料名称','事业部','运营','采购数量','累计入库数量','剩余入库数量','交货日期','创建时间','创建人','采购组织'];
 await h.upload('orders',input('订单.xlsx',[headers,['CGDD0001','2026/11/1','供应商甲','已审核','未关闭','正常','000123','商品甲','事业部甲','运营甲',10,8,2,'2026/11/20','2026/10/31 12:01:02','李奇','采购组织甲'],['CGDD0002','2026/11/1','供应商甲','创建','未关闭','正常','000123','商品甲','事业部甲','运营甲',3,0,3,'2026/11/21','2026/11/01 09:00:00','徐英','采购组织乙']]));
 await h.upload('receipts',input('入库.xlsx',[['单据类型','单据编号','入库日期','供应商','单据状态','物料编码','物料名称','实收数量','仓库','订单单号','SKU'],['标准采购入库','CGRK0001','2026/11/19','供应商甲','已审核','000123','商品甲',8,'仓库甲','CGDD0001','型号甲']]));
 await h.get('supplierGroupAll').click();await h.get('orderAll').click();
 assert.equal(h.get('download').disabled,false);assert.match(h.get('ordersStats').textContent,/采购数量 13.00/);assert.match(h.get('deliveriesPreview').innerHTML,/>按期</);
 await h.select('creatorGroup',['采购履约']);assert.match(h.get('ordersStats').textContent,/采购数量 13.00/);
 h.get('fulfillmentNames').value='李奇';await h.get('saveFulfillmentNames').click();assert.match(h.get('ordersStats').textContent,/采购数量 10.00/);assert.match(h.get('receiptsStats').textContent,/入库合计 8.00/);
 await h.select('creatorGroup',['非采购履约']);assert.match(h.get('ordersStats').textContent,/采购数量 3.00/);await h.get('download').click();
 assert.equal(h.exports[0].orders.rows[0][5],'CGDD0002');assert.equal(h.exports[0].receipts.rows.length,0);assert.equal(h.exports[0].deliveries.rows.length,0);
 h.exports.length=0;await h.get('creatorGroupAll').click();
 await h.select('creator',['徐英']);assert.match(h.get('ordersStats').textContent,/采购数量 3.00/);await h.get('download').click();
 assert.equal(h.exports[0].orders.rows[0][5],'CGDD0002');assert.equal(h.exports[0].receipts.rows.length,1);assert.equal(h.exports[0].deliveries.rows[0][5],'CGDD0001');
 h.exports.length=0;await h.get('creatorAll').click();
 await h.select('order',['已审核']);assert.match(h.get('ordersStats').textContent,/采购数量 10.00/);await h.get('download').click();
 assert.equal(h.exports[0].orders.rows[0][10],10);assert.equal(h.exports[0].deliveries.rows[0][14],'2026-11-19');assert.equal(h.exports[0].deliveries.rows[0][15],'2026-11-20');assert.deepEqual(h.exports[0].receipts.rows[0].slice(13),[8,0]);
 assert.doesNotMatch(h.get('receiptsPreview').innerHTML,/>入库数量</);assert.match(h.get('deliveriesPreview').innerHTML,/>入库数量</);
 assert.equal(h.exports[0].receipts.rows[0][12],'仓库甲');assert.equal(h.exports[0].deliveries.rows[0][11],'仓库甲');
 assert.equal(h.exports[0].orders.rows[0][5],'CGDD0001');assert.deepEqual(h.exports[0].receipts.rows[0].slice(5,7),['CGDD0001','CGRK0001']);
 assert.match(h.get('ordersPreview').innerHTML,/>采购订单号</);assert.match(h.get('ordersPreview').innerHTML,/>CGDD0001</);
 assert.match(h.get('receiptsPreview').innerHTML,/>采购订单号</);assert.match(h.get('receiptsPreview').innerHTML,/>采购入库号</);assert.match(h.get('receiptsPreview').innerHTML,/>CGRK0001</);
 assert.match(h.get('receiptsPreview').innerHTML,/>仓库名称</);assert.match(h.get('deliveriesPreview').innerHTML,/>仓库甲</);
 for(const kind of ['orders','receipts','deliveries']){assert.match(h.get(kind+'Preview').innerHTML,/>供应商</);assert.match(h.get(kind+'Preview').innerHTML,/>供应商甲</);}
 for(const kind of ['orders','receipts','deliveries']){
  assert.match(h.get(kind+'Preview').innerHTML,/<thead><tr><th scope="col">创建人<\/th>/);
  assert.match(h.get(kind+'Preview').innerHTML,/<tbody><tr><td>李奇<\/td>/);
  assert.equal(h.exports[0][kind].rows[0][0],'李奇');
  assert.match(h.get(kind+'Preview').innerHTML,/<th scope="col">采购组织<\/th><th scope="col">供应商<\/th>/);
  assert.match(h.get(kind+'Preview').innerHTML,/<td>采购组织甲<\/td><td>供应商甲<\/td>/);
  assert.equal(h.exports[0][kind].rows[0][3],'采购组织甲');
 }
 assert.equal(h.exports[0].orders.rows[0][6],'2026-11-01');assert.equal(h.exports[0].receipts.rows[0][7],'2026-11-19');
 assert.match(h.get('ordersPreview').innerHTML,/>采购日期</);assert.match(h.get('ordersPreview').innerHTML,/>2026-11-01</);assert.doesNotMatch(h.get('ordersPreview').innerHTML,/创建日期|2026-10-31/);assert.match(h.get('receiptsPreview').innerHTML,/>入库日期</);
});

test('缓存删除失败后坏分工替换留下失效标记，重开不会恢复旧字节',async()=>{
 const h=harness();await fill(h);const old=h.db.records.get('division');h.db.setFail(true);
 await h.upload('division',file('错误新分工.xlsx',{bad:true}));
 assert.equal(h.db.records.get('division'),old);assert.equal(h.storage.values.has('gylsjqx-kingdee-purchase-cache-invalid-division'),true);assert.equal(h.get('download').disabled,true);
 h.db.setFail(false);const reopened=harness({db:h.db,storage:h.storage});await flush();
 assert.equal(reopened.reads.some(r=>r.kind==='division'),false);assert.equal(h.db.records.has('division'),false);assert.equal(h.storage.values.has('gylsjqx-kingdee-purchase-cache-invalid-division'),false);
 assert.match(reopened.get('issues').textContent,/上次替换或清除未完成/);assert.equal(reopened.get('download').disabled,true);
 await reopened.upload('division',file('确认新分工.xlsx'));assert.equal(h.db.records.get('division').filename,'确认新分工.xlsx');
 assert.equal(h.storage.values.size,0);
});

test('缓存删除失败后清除仓库，重开仍要求新上传且不回退到旧仓库',async()=>{
 const h=harness();await fill(h);h.db.setFail(true);await h.get('clear-warehouses').click();
 assert.equal(h.db.records.has('warehouses'),true);assert.equal(h.storage.values.has('gylsjqx-kingdee-purchase-cache-invalid-warehouses'),true);assert.match(h.get('issues').textContent,/缓存未能清除/);
 h.db.setFail(false);const reopened=harness({db:h.db,storage:h.storage});await flush();
 assert.equal(reopened.reads.some(r=>r.kind==='warehouses'),false);assert.equal(h.db.records.has('warehouses'),false);assert.equal(reopened.get('download').disabled,true);
});

test('旧删除成功不能清除更新上传的失效标记',async()=>{
 const h=harness();await fill(h);const paused=h.db.holdNext('delete','division');
 const old=h.upload('division',file('旧请求.xlsx'));await flush();
 const key='gylsjqx-kingdee-purchase-cache-invalid-division',oldMarker=h.storage.values.get(key);
 h.db.setFail(true);const latest=h.upload('division',file('新错误.xlsx',{bad:true})),newMarker=h.storage.values.get(key);assert.notEqual(oldMarker,newMarker);
 paused.resolve();await old;await latest;
 assert.equal(h.storage.values.get(key),newMarker);assert.match(h.get('issues').textContent,/新错误.xlsx/);assert.equal(h.get('download').disabled,true);
});

test('本地标记和IndexedDB均不可用时明确说明旧缓存可能仍存在',async()=>{
 const h=harness();await fill(h);h.storage.setFail(true);h.db.setFail(true);
 await h.upload('division',file('错误替换.xlsx',{bad:true}));
 assert.equal(h.get('download').disabled,true);assert.match(h.get('issues').textContent,/无法保存缓存失效标记，旧缓存可能仍存在/);assert.equal(h.db.records.get('division').filename,'division.xlsx');
 assert.doesNotMatch(h.get('issues').textContent,/已停用旧缓存/);
});

test('同源内嵌由父文档触发下载，跨域或独立页面回退当前文档',async()=>{
 for(const parentMode of ['same-origin','cross-origin','standalone']){
  const h=harness({parentMode});await fill(h);await h.get('download').click();
  assert.deepEqual(h.downloads,['2026年11月金蝶采购订单和采购入库单.xlsx'],parentMode);
  const childAnchors=h.doc.body.children.filter(node=>node.tagName==='A');
  const parentAnchors=h.parentDoc.body.children.filter(node=>node.tagName==='A');
  assert.equal(parentAnchors.length,parentMode==='same-origin'?1:0,parentMode+' parent');
  assert.equal(childAnchors.length,parentMode==='same-origin'?0:1,parentMode+' child');
  const anchor=(parentMode==='same-origin'?parentAnchors:childAnchors)[0];
  assert.equal(anchor.href,'blob:test');assert.equal(anchor.download,h.downloads[0]);
  assert.match(h.get('status').textContent,/已生成/);assert.equal(h.get('download').disabled,false);
 }
});

test('仓库多选以OR传入筛选，清空与全选不同，预览下载一致',async()=>{
 const h=harness();await fill(h);
 assert.equal(h.builds.at(-1).settings.warehouseTypes,null);
 assert(h.warehouseInputs().every(input=>input.checked));assert.equal(h.get('warehouseSummary').textContent,'全部');
 await h.get('warehouseNone').click();
 assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,[]);assert(h.warehouseInputs().every(input=>!input.checked));assert.equal(h.get('warehouseSummary').textContent,'未选仓库');
 assert.equal(h.get('receiptsCount').textContent,'（0 条）');assert.equal(h.get('download').disabled,false);
 await h.get('download').click();assert.equal(h.exports.at(-1).receipts.rows.length,0);
 await h.checkWarehouse('材料仓',true);await h.checkWarehouse('配件仓',true);
 assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,['材料仓','配件仓']);assert.equal(h.get('warehouseSummary').textContent,'已选 2 项');assert.equal(h.get('receiptsCount').textContent,'（2 条）');
 assert.match(h.get('receiptsPreview').innerHTML,/>材料仓</);assert.match(h.get('receiptsPreview').innerHTML,/>配件仓</);assert.doesNotMatch(h.get('receiptsPreview').innerHTML,/>未匹配仓库</);
 await h.get('download').click();assert.deepEqual(h.exports.at(-1).receipts.rows.map(row=>row[11]),['材料仓','配件仓']);
 await h.checkWarehouse('材料仓',false);assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,['配件仓']);
 await h.checkWarehouse('配件仓',false);assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,[]);assert.equal(h.get('warehouseSummary').textContent,'未选仓库');
 await h.get('warehouseAll').click();assert.equal(h.builds.at(-1).settings.warehouseTypes,null);assert(h.warehouseInputs().every(input=>input.checked));assert.equal(h.get('receiptsCount').textContent,'（3 条）');
 await h.get('download').click();assert.equal(h.exports.at(-1).receipts.rows.length,3);
});

test('仓库多选在月份及单据状态切换时保留，修改时不重读文件',async()=>{
 const h=harness();await fill(h);await h.checkWarehouse('配件仓',false);
 const expected=['材料仓','未匹配仓库'],reads=h.reads.length;
 for(const [id,value] of [['reportMonth','2026-10'],['orderStatus','创建'],['receiptStatus','审核中']]){
  if(id==='reportMonth')await h.select('month',[value]);else await h.select(id==='orderStatus'?'order':'receipt',[value]);
  assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,expected);
  assert.deepEqual(h.warehouseInputs().filter(input=>input.checked).map(input=>input.value),expected);
 }
 assert.equal(h.reads.length,reads);await h.get('download').click();assert.equal(h.exports.at(-1).month,'2026-10');assert.deepEqual(h.exports.at(-1).receipts.rows.map(row=>row[11]),expected);
});

test('替换或移除入库与仓库来源重置全选，替换订单或分工保留选择',async()=>{
 const h=harness();await fill(h);
 for(const kind of ['orders','division']){
  await h.get('warehouseNone').click();await h.checkWarehouse('配件仓',true);
  await h.upload(kind,file('新'+kind+'.xlsx'));assert.deepEqual(h.builds.at(-1).settings.warehouseTypes,['配件仓']);
 }
 for(const kind of ['receipts','warehouses']){
  await h.get('warehouseNone').click();await h.checkWarehouse('材料仓',true);
  await h.upload(kind,file('替换'+kind+'.xlsx'));assert.equal(h.builds.at(-1).settings.warehouseTypes,null);assert(h.warehouseInputs().every(input=>input.checked));
  await h.get('warehouseNone').click();await h.checkWarehouse('配件仓',true);
  await h.get('clear-'+kind).click();assert.equal(h.get('warehouseSummary').textContent,'全部');assert.equal(h.warehouseInputs().length,0);assert.equal(h.get('download').disabled,true);
  await h.upload(kind,file('重传'+kind+'.xlsx'));assert.equal(h.builds.at(-1).settings.warehouseTypes,null);assert(h.warehouseInputs().every(input=>input.checked));
 }
});


test('两类单据状态支持多选、清空、全选，切月保留；只重置被替换来源的筛选',async()=>{
 const h=harness();await fill(h);
 for(const [name,key,values,source] of [['order','orderStatuses',['创建','（空白）'],'orders'],['receipt','receiptStatuses',['已审核','审核中'],'receipts']]){
  assert.deepEqual(h.builds.at(-1).settings[key],['已审核']);
  await h.select(name,values);assert.deepEqual(h.builds.at(-1).settings[key],values);
  assert(h.filterInputs(name).filter(input=>input.checked).every(input=>values.includes(input.value)));
  const reads=h.reads.length;await h.select('month',['2026-10']);assert.equal(h.reads.length,reads);assert.deepEqual(h.builds.at(-1).settings[key],values);
  await h.get(name+'None').click();assert.deepEqual(h.builds.at(-1).settings[key],[]);assert.equal(h.get(name+'Summary').textContent,'未选状态');
  await h.get(name+'All').click();assert.equal(h.builds.at(-1).settings[key],null);assert.equal(h.get(name+'Summary').textContent,'全部');
  await h.select(name,[values[0]]);await h.upload('division',file('新分工.xlsx'));assert.deepEqual(h.builds.at(-1).settings[key],[values[0]]);
  await h.upload(source,file('替换来源.xlsx'));assert.deepEqual(h.builds.at(-1).settings[key],['已审核']);
  await h.select(name,[values[0]]);await h.get('clear-'+source).click();assert.equal(h.get(name+'Summary').textContent,'已审核');assert.deepEqual(h.filterInputs(name).map(input=>input.value),['已审核']);
  await h.upload(source,file('重传来源.xlsx'));
 }
});

test('选项内点击保留面板，点击其他筛选或页面外部收起，首页父页面同样生效',async()=>{
 const h=harness({parentMode:'same-origin'});await fill(h);
 for(const name of ['order','creatorGroup','creator','supplierGroup','receipt','warehouse']){
  const panel=h.get(name+'Filter');panel.open=true;
  await h.doc.dispatch('click',h.filterInputs(name)[0]);assert.equal(panel.open,true,'选项内点击');
  await h.doc.dispatch('click',h.get(name+'None'));assert.equal(panel.open,true,'清空按钮内点击');
  await h.doc.dispatch('click',h.get(name==='order'?'receiptSummary':'orderSummary'));assert.equal(panel.open,false,'点击其他筛选');
  panel.open=true;await h.doc.dispatch('click',h.get('reportMonth'));assert.equal(panel.open,false,'页面其他位置');
  panel.open=true;await h.parentDoc.dispatch('click',h.parentDoc.body);assert.equal(panel.open,false,'首页父页面');
 }
});


test('创建人多选与状态独立，切月和替换入库保留，替换订单重置',async()=>{
 const h=harness();await fill(h);assert.equal(h.builds.at(-1).settings.orderCreators,null);
 await h.select('creator',['李奇','徐英']);assert.deepEqual(h.builds.at(-1).settings.orderCreators,['李奇','徐英']);assert.equal(h.get('creatorSummary').textContent,'已选 2 项');
 const reads=h.reads.length;await h.select('month',['2026-10']);await h.select('order',['已审核']);assert.equal(h.reads.length,reads);
 assert.deepEqual(h.builds.at(-1).settings.orderCreators,['李奇','徐英']);
 await h.upload('receipts',file('新入库.xlsx'));assert.deepEqual(h.builds.at(-1).settings.orderCreators,['李奇','徐英']);
 await h.get('creatorNone').click();assert.deepEqual(h.builds.at(-1).settings.orderCreators,[]);assert.equal(h.get('creatorSummary').textContent,'未选创建人');
 await h.get('creatorAll').click();assert.equal(h.builds.at(-1).settings.orderCreators,null);
 await h.select('creator',['（空白）']);await h.upload('orders',file('新订单.xlsx'));assert.equal(h.builds.at(-1).settings.orderCreators,null);
 await h.select('creator',['李奇']);await h.get('clear-orders').click();assert.equal(h.filterInputs('creator').length,0);assert.equal(h.get('creatorSummary').textContent,'全部');
});


test('采购履约分类默认采购履约，可与创建人叠加；换订单重置分类但保留人员名单',async()=>{
 const h=harness();await fill(h);assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,['采购履约']);
 await h.select('creatorGroup',['采购履约']);await h.select('creator',['李奇']);
 assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,['采购履约']);assert.deepEqual(h.builds.at(-1).settings.orderCreators,['李奇']);
 await h.select('month',['2026-10']);await h.upload('receipts',file('新入库.xlsx'));assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,['采购履约']);
 await h.get('creatorGroupNone').click();assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,[]);assert.equal(h.get('creatorGroupSummary').textContent,'未选分类');
 await h.select('creatorGroup',['采购履约','非采购履约']);assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,['采购履约','非采购履约']);
 const names=h.get('fulfillmentNames').value;await h.upload('orders',file('新订单.xlsx'));assert.deepEqual(h.builds.at(-1).settings.orderCreatorGroups,['采购履约']);assert.equal(h.get('fulfillmentNames').value,names);
});

test('真实核心联动：分类缩小创建人选项，保留有效选择，失效恢复全部，主动清空不覆盖',async()=>{
 const real=require('../kingdee-purchase-core.js');
 const h=harness({core:{build:real.build}});await flush();
 const order={date:'2026-11-01',supplier:'供应商甲',material:'0001',sku:'SKU',name:'商品',department:'事业部',operator:'运营',closing:'未关闭',business:'正常',quantity:10,delivered:0,remaining:10,deadline:'2026-11-20',status:'已审核'};
 await h.upload('orders',file('订单.xlsx',{rows:['李奇','徐英','外部人员',''].map((creator,i)=>({...order,number:'PO'+i,creator}))}));
 await h.upload('division',file('分工.xlsx',{rows:[]}));await h.upload('warehouses',file('仓库.xlsx',{rows:[]}));await h.upload('receipts',file('入库.xlsx',{rows:[]}));
 const names=()=>h.filterInputs('creator').map(node=>node.value);
 await h.get('supplierGroupAll').click();await h.get('creatorGroupAll').click();
 assert.deepEqual(names(),['李奇','徐英','外部人员','（空白）']);
 await h.select('creator',['李奇','外部人员']);
 await h.check('creatorGroup','非采购履约',false);await h.check('creatorGroup','（空白）',false);
 assert.deepEqual(names(),['李奇','徐英']);assert.equal(h.get('creatorSummary').textContent,'已选 1 项');
 assert.deepEqual(h.filterInputs('creator').filter(node=>node.checked).map(node=>node.value),['李奇']);
 await h.get('download').click();assert.equal(h.exports.at(-1).orders.rows.length,1);assert.equal(h.exports.at(-1).orders.rows[0][5],'PO0');
 await h.check('creatorGroup','非采购履约',true);await h.check('creatorGroup','采购履约',false);
 assert.deepEqual(names(),['外部人员']);assert.equal(h.get('creatorSummary').textContent,'全部');
 await h.get('download').click();assert.equal(h.exports.at(-1).orders.rows[0][5],'PO2');
 await h.get('creatorNone').click();await h.get('creatorGroupAll').click();
 assert.equal(h.get('creatorSummary').textContent,'未选创建人');await h.get('download').click();assert.equal(h.exports.at(-1).orders.rows.length,0);
 await h.get('creatorAll').click();await h.select('creatorGroup',['（空白）']);assert.deepEqual(names(),['（空白）']);
 await h.get('creatorGroupNone').click();assert.deepEqual(names(),[]);await h.get('download').click();assert.equal(h.exports.at(-1).orders.rows.length,0);
 await h.get('creatorGroupAll').click();assert.deepEqual(names(),['李奇','徐英','外部人员','（空白）']);
 await h.select('creatorGroup',['采购履约']);await h.select('creator',['李奇']);
 h.get('fulfillmentNames').value='徐英\n外部人员';await h.get('saveFulfillmentNames').click();
 assert.deepEqual(names(),['徐英','外部人员']);assert.equal(h.get('creatorSummary').textContent,'全部');
 await h.get('download').click();assert.deepEqual(h.exports.at(-1).orders.rows.map(row=>row[5]),['PO1','PO2']);
});

test('人员名单增改去重后立即重算并缓存，重新打开恢复；空名单不覆盖',async()=>{
 const h=harness();await fill(h);const original=h.get('fulfillmentNames').value;assert.equal(original.split('\n').length,16);
 h.get('fulfillmentNames').value=original+'\n新增同事，新增同事';const reads=h.reads.length;await h.get('saveFulfillmentNames').click();
 const key='gylsjqx-kingdee-purchase-fulfillment-creators';const saved=JSON.parse(h.storage.getItem(key));assert.equal(saved.length,17);assert.equal(saved.at(-1),'新增同事');
 assert.equal(h.reads.length,reads);assert.deepEqual(h.builds.at(-1).settings.fulfillmentCreators,saved);assert.match(h.get('fulfillmentRosterStatus').textContent,/已保存 17 位/);
 const reopened=harness({storage:h.storage,db:h.db});await flush();assert.equal(reopened.get('fulfillmentNames').value,saved.join('\n'));
 reopened.get('fulfillmentNames').value='李奇\n徐英';await reopened.get('saveFulfillmentNames').click();assert.deepEqual(JSON.parse(h.storage.getItem(key)),['李奇','徐英']);
 reopened.get('fulfillmentNames').value=' \n ';await reopened.get('saveFulfillmentNames').click();assert.deepEqual(JSON.parse(h.storage.getItem(key)),['李奇','徐英']);assert.match(reopened.get('fulfillmentRosterStatus').textContent,/至少保留一位/);
});

test('人员名单缓存损坏或无法存储时明确提示，本次名单仍可使用',async()=>{
 const key='gylsjqx-kingdee-purchase-fulfillment-creators';
 for(const invalid of ['bad json','null','[]','[" "]','[7]']){
  const storage=localStore();storage.setItem(key,invalid);const h=harness({storage});await flush();
  assert.equal(h.get('fulfillmentNames').value.split('\n').length,16);assert.match(h.get('fulfillmentRosterStatus').textContent,/无法恢复/);
 }
 const h=harness();await fill(h);h.storage.setFail(true);h.get('fulfillmentNames').value='新增同事';await h.get('saveFulfillmentNames').click();
 assert.deepEqual(h.builds.at(-1).settings.fulfillmentCreators,['新增同事']);assert.match(h.get('fulfillmentRosterStatus').textContent,/本次名单已生效.*未能保存/);assert.equal(h.get('download').disabled,false);
});


test('供应商分类可多选，切月保留；更换订单或入库重置，两份维表不影响选择',async()=>{
 const h=harness();await fill(h);assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商']);
 await h.select('supplierGroup',['内部交易供应商']);assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商']);
 const reads=h.reads.length;await h.select('month',['2026-10']);assert.equal(h.reads.length,reads);assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商']);
 for(const kind of ['division','warehouses']){await h.upload(kind,file('新'+kind+'.xlsx'));assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商']);}
 await h.check('supplierGroup','非内部交易供应商',true);assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商','非内部交易供应商']);
 await h.get('supplierGroupNone').click();assert.deepEqual(h.builds.at(-1).settings.supplierGroups,[]);assert.equal(h.get('supplierGroupSummary').textContent,'未选分类');
 for(const kind of ['orders','receipts']){
  await h.select('supplierGroup',['内部交易供应商']);await h.upload(kind,file('替换'+kind+'.xlsx'));assert.deepEqual(h.builds.at(-1).settings.supplierGroups,['内部交易供应商']);
  await h.select('supplierGroup',['内部交易供应商']);await h.get('clear-'+kind).click();assert.equal(h.get('supplierGroupSummary').textContent,'内部交易供应商');assert.deepEqual(h.filterInputs('supplierGroup').map(input=>input.value),['内部交易供应商']);
  await h.upload(kind,file('重传'+kind+'.xlsx'));
 }
});

test('真实核心集成：内部交易供应商筛选同步三个预览和导出，与采购履约分类叠加',async()=>{
 const real=require('../kingdee-purchase-core.js');const h=harness({core:{build:real.build}});await flush();
 const order={date:'2026-11-01',material:'0001',sku:'SKU',name:'商品',department:'事业部',operator:'运营',organization:'采购组织',closing:'未关闭',business:'正常',quantity:10,delivered:4,remaining:6,deadline:'2026-11-20',status:'已审核'};
 const suppliers=['MATESIDE GLOBAL US INC.','测试外部供应商有限公司'];
 await h.upload('orders',file('订单.xlsx',{rows:suppliers.map((supplier,i)=>({...order,number:'PO'+i,supplier,creator:i?'外部人员':'李奇'}))}));
 await h.upload('division',file('分工.xlsx',{rows:[]}));await h.upload('warehouses',file('仓库.xlsx',{rows:[{warehouse:'仓库甲',type:'材料仓'}]}));
 await h.upload('receipts',file('入库.xlsx',{rows:suppliers.map((supplier,i)=>({date:'2026-11-10',supplier,material:'0001',sku:'SKU',name:'商品',number:'RK'+i,order:'PO'+i,status:'已审核',type:'标准采购入库',quantity:4,warehouse:'仓库甲'}))}));
 await h.get('creatorGroupAll').click();
 for(const [group,supplier] of [['内部交易供应商',suppliers[0]],['非内部交易供应商',suppliers[1]]]){
  await h.select('supplierGroup',[group]);await h.get('download').click();
  for(const kind of ['orders','receipts','deliveries']){
   assert.equal(h.get(kind+'Count').textContent,'（1 条）');assert(h.get(kind+'Preview').innerHTML.includes('<td>'+supplier+'</td>'));
   assert.deepEqual(h.exports.at(-1)[kind].rows.map(row=>row[4]),[supplier]);
  }
 }
 await h.select('creatorGroup',['采购履约']);await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,0);
 await h.get('supplierGroupAll').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.deepEqual(h.exports.at(-1)[kind].rows.map(row=>row[4]),[suppliers[0]]);
 await h.get('creatorGroupAll').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,2);
});


test('内部供应商名单可增改删除、标准化去重，持久保存且刷新恢复，允许清空',async()=>{
 const h=harness();await fill(h);const defaults=require('../kingdee-purchase-core.js').DEFAULT_INTERNAL_SUPPLIERS;
 assert.equal(h.get('internalSupplierNames').value,defaults.join('\n'));assert.match(h.get('supplierRosterSummary').textContent,/4 家/);
 const reads=h.reads.length,roster=h.get('fulfillmentNames').value,key='gylsjqx-kingdee-purchase-internal-suppliers';
 h.get('internalSupplierNames').value=' 新增供应商有限公司 \n新增供应商有限公司\nAcme, Inc.\n acme, inc. ';
 await h.get('saveInternalSuppliers').click();
 const expected=['新增供应商有限公司','acme, inc.'];assert.deepEqual(h.builds.at(-1).settings.internalSuppliers,expected);
 assert.equal(h.reads.length,reads);assert.equal(h.get('fulfillmentNames').value,roster);assert.deepEqual(JSON.parse(h.storage.getItem(key)),expected);
 assert.match(h.get('supplierRosterStatus').textContent,/已保存 2 家/);
 const reopened=harness({storage:h.storage,db:h.db});await flush();assert.equal(reopened.get('internalSupplierNames').value,expected.join('\n'));
 reopened.get('internalSupplierNames').value=' \n ';await reopened.get('saveInternalSuppliers').click();assert.deepEqual(JSON.parse(h.storage.getItem(key)),[]);
 assert.match(reopened.get('supplierRosterSummary').textContent,/0 家/);
 const empty=harness({storage:h.storage});await flush();assert.equal(empty.get('internalSupplierNames').value,'');assert.match(empty.get('supplierRosterSummary').textContent,/0 家/);
});

test('供应商名单缓存异常使用默认并提示，存储失败时本次名单生效且不伪称保存',async()=>{
 const key='gylsjqx-kingdee-purchase-internal-suppliers',defaults=require('../kingdee-purchase-core.js').DEFAULT_INTERNAL_SUPPLIERS;
 for(const invalid of ['bad json','null','{}','[" "]','[7]']){
  const storage=localStore();storage.setItem(key,invalid);const h=harness({storage});await flush();
  assert.equal(h.get('internalSupplierNames').value,defaults.join('\n'));assert.match(h.get('supplierRosterStatus').textContent,/无法恢复/);assert.equal(storage.getItem(key),invalid);
 }
 const h=harness();await fill(h);h.storage.setFail(true);h.get('internalSupplierNames').value='新供应商';await h.get('saveInternalSuppliers').click();
 assert.deepEqual(h.builds.at(-1).settings.internalSuppliers,['新供应商']);assert.match(h.get('supplierRosterStatus').textContent,/本次名单已生效.*未能保存/);assert.equal(h.get('download').disabled,false);
});

test('真实核心集成：供应商名单保存立即更新三表，保留分类选择并传递同一下载结果',async()=>{
 const real=require('../kingdee-purchase-core.js'),h=harness({core:{build:real.build}});await flush();
 const suppliers=['MATESIDE GLOBAL US INC.','新增供应商有限公司'];
 const order={date:'2026-11-01',material:'0001',sku:'SKU',name:'商品',department:'事业部',operator:'运营',organization:'采购组织',creator:'李奇',closing:'未关闭',business:'正常',quantity:10,delivered:4,remaining:6,deadline:'2026-11-20',status:'已审核'};
 await h.upload('orders',file('订单.xlsx',{rows:suppliers.map((supplier,i)=>({...order,number:'PO'+i,supplier}))}));
 await h.upload('division',file('分工.xlsx',{rows:[]}));await h.upload('warehouses',file('仓库.xlsx',{rows:[{warehouse:'仓库甲',type:'材料仓'}]}));
 await h.upload('receipts',file('入库.xlsx',{rows:suppliers.map((supplier,i)=>({date:'2026-11-10',supplier,material:'0001',sku:'SKU',name:'商品',number:'RK'+i,order:'PO'+i,status:'已审核',type:'标准采购入库',quantity:4,warehouse:'仓库甲'}))}));
 await h.select('supplierGroup',['内部交易供应商']);await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.deepEqual(h.exports.at(-1)[kind].rows.map(row=>row[4]),[suppliers[0]]);
 h.get('internalSupplierNames').value=suppliers[1];await h.get('saveInternalSuppliers').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries']){
  assert.deepEqual(h.exports.at(-1)[kind].rows.map(row=>row[4]),[suppliers[1]]);
  assert(h.get(kind+'Preview').innerHTML.includes('<td>'+suppliers[1]+'</td>'));assert.equal(h.get(kind+'Count').textContent,'（1 条）');
 }
 assert.equal(h.get('supplierGroupSummary').textContent,'内部交易供应商');
 h.get('internalSupplierNames').value='';await h.get('saveInternalSuppliers').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,0);
 await h.select('supplierGroup',['非内部交易供应商']);await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.deepEqual(h.exports.at(-1)[kind].rows.map(row=>row[4]),suppliers);
});

test('可选商品维度上传、分类多选和导出使用最新来源，移除与失败清除旧结果',async()=>{
 const h=harness();await fill(h);assert.equal(h.get('productGroup').disabled,true);assert.equal(h.get('download').disabled,false);
 await h.upload('products',file('商品维度.xlsx'));assert.equal(h.get('productGroup').disabled,false);
 assert.deepEqual(h.filterInputs('productGroup').map(n=>n.value),['成品','配件','待核对']);
 await h.select('productGroup',['配件']);assert.deepEqual(h.builds.at(-1).settings.productGroups,['配件']);
 h.get('productGroupFilter').open=true;await h.doc.dispatch('click',h.get('status'));assert.equal(h.get('productGroupFilter').open,false);
 await h.get('download').click();assert.equal(h.exports.length,1);
 assert.equal(h.db.records.get('products').filename,'商品维度.xlsx');
 await h.upload('products',file('新维度.xlsx',{name:'新'}));assert.equal(h.builds.at(-1).sources.products.filename,'新维度.xlsx');assert.equal(h.builds.at(-1).settings.productGroups,null);
 const pending=deferred(),slow=h.upload('products',file('慢维度.xlsx',{}, {arrayBuffer:()=>pending.promise}));
 assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);
 await h.upload('products',file('最新维度.xlsx'));pending.resolve(encode({name:'旧'}));await slow;
 assert.equal(h.builds.at(-1).sources.products.filename,'最新维度.xlsx');
 await h.upload('products',file('坏维度.xlsx',{bad:true}));assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);
 await h.get('clear-products').click();assert.equal(h.get('download').disabled,false);assert.equal(h.builds.at(-1).sources.products,undefined);assert.equal(h.get('productGroup').disabled,true);
 await h.upload('products',file('有公式错误.xlsx',{errors:['销售产品线公式错误']}));assert.equal(h.get('download').disabled,true);
 const reopened=harness({db:h.db});await flush();assert.equal(reopened.get('productsReference').textContent,'尚未上传');assert.equal(reopened.get('productGroup').disabled,true);
});

test('商品维度自动保存并恢复文件和引用时间，重新上传业务文件后使用缓存分类',async()=>{
 const h=harness();await fill(h);await h.upload('products',file('商品维度最新版.xlsx',{name:'当前分类'}));
 const saved=h.db.records.get('products');assert.equal(saved.filename,'商品维度最新版.xlsx');assert(saved.referenceTime);assert(saved.bytes);
 const reopened=harness({db:h.db,storage:h.storage});await flush();
 assert.match(reopened.get('productsReference').textContent,/商品维度最新版.xlsx/);assert.match(reopened.get('productsReference').textContent,/已从浏览器恢复/);assert(reopened.get('productsReference').textContent.includes(saved.referenceTime));
 assert.equal(reopened.get('ordersReference').textContent,'尚未上传');assert.equal(reopened.get('receiptsReference').textContent,'尚未上传');assert.equal(reopened.get('download').disabled,true);
 await reopened.upload('orders',file('订单.xlsx'));await reopened.upload('receipts',file('入库.xlsx'));assert.equal(reopened.get('download').disabled,false);
 assert.equal(reopened.builds.at(-1).sources.products.rows[0].name,'当前分类');
 await reopened.select('productGroup',['配件']);assert.deepEqual(reopened.builds.at(-1).settings.productGroups,['配件']);
 await reopened.get('clear-products').click();assert.equal(reopened.db.records.has('products'),false);assert.equal(reopened.get('download').disabled,false);
 const cleared=harness({db:h.db,storage:h.storage});await flush();assert.equal(cleared.get('productsReference').textContent,'尚未上传');
});

test('商品维度慢恢复不覆盖新上传；坏文件替换删除旧缓存',async()=>{
 const pending=deferred(),started=deferred();
 const db=database({products:{filename:'旧缓存.xlsx',referenceTime:'2026/12/1 10:00',bytes:encode({slow:true})}});
 const h=harness({db,core:{readBook:async bytes=>{const data=JSON.parse(Buffer.from(bytes));if(data.slow){started.resolve();await pending.promise;}return data;}}});
 await started.promise;await h.upload('products',file('新商品维度.xlsx',{name:'新分类'}));pending.resolve();await flush();
 assert.equal(db.records.get('products').filename,'新商品维度.xlsx');assert.match(h.get('productsReference').textContent,/新商品维度.xlsx/);
 await fill(h);assert.equal(h.builds.at(-1).sources.products.rows[0].name,'新分类');
 await h.upload('products',file('错误维度.xlsx',{bad:true}));assert.equal(db.records.has('products'),false);assert.equal(h.get('download').disabled,true);
 const reopened=harness({db,storage:h.storage});await flush();assert.equal(reopened.get('productsReference').textContent,'尚未上传');
});

test('商品维度缓存损坏明确提示并清理，存储失败本次可用且旧缓存不复活',async()=>{
 const bad=database({products:{filename:'坏缓存.xlsx',referenceTime:'2026/12/1',bytes:encode({errors:['公式错误']})}}),broken=harness({db:bad});await flush();
 assert.equal(bad.records.has('products'),false);assert.match(broken.get('issues').textContent,/商品维度表.*缓存恢复失败/);assert.equal(broken.get('download').disabled,true);
 const h=harness();await fill(h);await h.upload('products',file('旧维度.xlsx'));
 h.db.setFail(true);await h.upload('products',file('新维度.xlsx',{name:'新分类'}));
 assert.equal(h.get('download').disabled,false);assert.equal(h.builds.at(-1).sources.products.rows[0].name,'新分类');assert.match(h.get('issues').textContent,/商品维度表.*未保存缓存/);
 assert(h.storage.getItem('gylsjqx-kingdee-purchase-cache-invalid-products'));
 h.db.setFail(false);const reopened=harness({db:h.db,storage:h.storage});await flush();
 assert.equal(h.db.records.has('products'),false);assert.match(reopened.get('issues').textContent,/商品维度表.*旧缓存已停用/);assert.equal(reopened.get('download').disabled,true);
});

test('月份多选、全选、清空与其他筛选联用，下载使用完整月份集合',async()=>{
 const h=harness();await fill(h);const reads=h.reads.length;
 assert.deepEqual(h.filterInputs('month').map(n=>n.value),['2026-10','2026-11']);
 await h.select('month',['2026-10','2026-11']);assert.deepEqual(h.builds.at(-1).settings.months,['2026-10','2026-11']);assert.equal(h.get('monthSummary').textContent,'已选 2 个月');
 await h.select('supplierGroup',['内部交易供应商']);assert.deepEqual(h.builds.at(-1).settings.months,['2026-10','2026-11']);assert.equal(h.reads.length,reads);
 await h.get('download').click();assert.equal(h.downloads.at(-1),'2026年10月-2026年11月（2个月）金蝶采购订单和采购入库单.xlsx');
 h.get('monthFilter').open=true;await h.doc.dispatch('click',h.get('status'));assert.equal(h.get('monthFilter').open,false);
 await h.get('monthNone').click();assert.equal(h.get('download').disabled,true);assert.equal(h.get('result').hidden,true);assert.match(h.get('status').textContent,/至少选择一个/);
 await h.get('monthAll').click();assert.equal(h.get('download').disabled,false);assert.deepEqual(h.builds.at(-1).settings.months,['2026-10','2026-11']);
 await h.upload('receipts',file('12月入库.xlsx',{date:'2026-12-01'}));assert.deepEqual(h.builds.at(-1).settings.months,['2026-10','2026-11','2026-12']);
});

test('默认已审核、采购履约、内部交易同步三表和下载，手动全选、清空及文件替换可用',async()=>{
 const real=require('../kingdee-purchase-core.js'),h=harness({core:{build:real.build}});await flush();
 const defaults={order:'已审核',creatorGroup:'采购履约',supplierGroup:'内部交易供应商',receipt:'已审核'};
 for(const [name,value] of Object.entries(defaults))assert.equal(h.get(name+'Summary').textContent,value);
 const order={date:'2026-11-01',material:'0001',sku:'SKU',name:'商品',department:'事业部',operator:'运营',organization:'采购组织',supplier:'MATESIDE GLOBAL US INC.',creator:'李奇',closing:'未关闭',business:'正常',quantity:10,delivered:4,remaining:6,deadline:'2026-11-20',status:'已审核'};
 const orders=[{}, {status:'创建'}, {supplier:'外部供应商'}, {creator:'外部人员'}, {}].map((extra,i)=>({...order,...extra,number:'PO'+i}));
 const receipts=orders.map((o,i)=>({date:'2026-11-10',supplier:o.supplier,material:'0001',sku:'SKU',name:'商品',number:'RK'+i,order:o.number,status:[1,4].includes(i)?'审核中':'已审核',type:'标准采购入库',quantity:4,warehouse:'仓库甲'}));
 await h.upload('division',file('分工.xlsx',{rows:[]}));await h.upload('warehouses',file('仓库.xlsx',{rows:[{warehouse:'仓库甲',type:'材料仓'}]}));
 await h.upload('orders',file('订单.xlsx',{rows:orders}));await h.upload('receipts',file('入库.xlsx',{rows:receipts}));
 await h.get('download').click();
 assert.deepEqual(h.exports.at(-1).orders.rows.map(r=>r[5]),['PO0','PO4']);
 assert.deepEqual(h.exports.at(-1).receipts.rows.map(r=>r[6]),['RK0']);assert.equal(h.exports.at(-1).deliveries.rows.length,1);
 assert.deepEqual(h.filterInputs('creator').map(e=>e.value),['李奇']);
 for(const name of Object.keys(defaults))await h.get(name+'All').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,5);
 await h.get('supplierGroupNone').click();await h.get('download').click();
 for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,0);
 await h.upload('orders',file('无已审核.xlsx',{rows:orders.map(o=>({...o,status:'创建'}))}));
 await h.upload('receipts',file('无已审核入库.xlsx',{rows:receipts.map(r=>({...r,status:'审核中'}))}));
 for(const [name,value] of Object.entries(defaults))assert.equal(h.get(name+'Summary').textContent,value);
 await h.get('download').click();for(const kind of ['orders','receipts','deliveries'])assert.equal(h.exports.at(-1)[kind].rows.length,0);
 await h.upload('orders',file('最新订单.xlsx',{rows:orders}));await h.upload('receipts',file('最新入库.xlsx',{rows:receipts}));
 await h.get('download').click();assert.equal(h.exports.at(-1).orders.rows.length,2);assert.equal(h.exports.at(-1).receipts.rows.length,1);
 const reopened=harness({db:h.db,storage:h.storage});await flush();
 for(const [name,value] of Object.entries(defaults))assert.equal(reopened.get(name+'Summary').textContent,value);
});
