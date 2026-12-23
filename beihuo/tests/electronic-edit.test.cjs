const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { test } = require('node:test');
const X = require('../../vendor/xlsx.full.min.js');
function loadApp() {
  const elements = new Map();
  const context = vm.createContext({ console, document: { querySelector(selector) {
    if (!elements.has(selector)) elements.set(selector, {});
    return elements.get(selector);
  } }, window: { XLSX: X } });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../file-library.js'), 'utf8').replace(/\ninit\(\)\.catch\([\s\S]*$/, ''), context);
  const run = code => vm.runInContext(code, context);
  run('state.activeCategory="electronic";state.dirty=false;renderDemandDashboard=()=>{}');
  return { context, elements, run };
}
function record(rows, sheetName = '需求', id = 'demand-electronic', edit) {
  const book = X.utils.book_new(), sheet = X.utils.aoa_to_sheet(rows);
  if (edit) edit(sheet);
  X.utils.book_append_sheet(book, sheet, sheetName);
  const bytes = X.write(book, { type: 'buffer', bookType: 'xlsx' });
  return { id, name: `${sheetName}.xlsx`, applied: true, file: { name: `${sheetName}.xlsx`, arrayBuffer: async () => bytes } };
}
const header = ['序号', '', '物料名称', '规格型号', '需求数量', '单位'];
function fixtures(rows = [['1', '0001', '源名称', '14.8V', 2.345, 'pcs']], edit) {
  return {
    demand: record([['采购BOM'], header, ...rows], 'BOM', 'demand-electronic', edit),
    category: record([['物料编码', 'SKU', '物料名称'], ['0001', 'DIM-SKU', '维度名称']], '商品', 'file-1'),
    purchaseDivision: record([
      ['备货OA物料编码', '正确物料编码', '采购下单人', '供应商简称', '起订量', '生产周期'],
      ['0001', '0001', '李奇', '供应商甲', 2, 30],
      ['0002', '0002', '徐英', '供应商乙', 0, '20天'],
      ['OLD-1', '0001', '孙立柱', '旧编码供应商', 10, 40],
      ['OLD-3', '0003', '操思敏', '正确码补充供应商', 1, 25],
      ['0004', '0004', '李奇', '候选甲', 5, 30],
      ['0004', '0004', '徐英', '候选乙', 10, 40],
    ], '产品线明细', 'file-2'),
    roster: record([['姓名', '一级部门'], ['测试申请人', '测试事业部']], '花名册', 'file-3'),
  };
}
async function build(app, records) { app.context.records = records; return app.run('buildDemandAllocationRows(records,"electronic")'); }

test('电控BOM识别无名编码列，11条66800，斜杠空白有来源提示，序号空行和合计忽略', async () => {
  const app = loadApp(), amounts = [10000,6000,2000,10000,8000,5000,8000,7000,10000,500,300];
  const input = [...amounts.map((amount,i)=>[i+1,String(i+1).padStart(4,'0'),'物料'+i,'规格'+i,amount,'个']),
    ...Array.from({length:10},(_,i)=>[i+12,'SKIP'+i,'无需求物料','/','/','个']), [28], ['合计','','','',66800]];
  const rows = await build(app, fixtures(input));
  assert.equal(rows.length, 11); assert.equal(rows.reduce((s,r)=>s+r.quantityNumber,0),66800);
  assert.equal(rows.skippedRows.length,10); assert.equal(rows.skippedRows[0].sourceRowNumber,14);
  assert.match(rows.importNotes[0], /BOM.xlsx \/ BOM!B2/);
  assert.equal(rows[0].oaMaterialCode,'0001'); assert.equal(rows[0].specification,'规格0'); assert.equal(rows[0].unit,'个');
  assert.equal(rows[0].materialName,'维度名称'); assert.equal(rows[0].sku,'DIM-SKU');
});

test('电控按表头读取变动列位置，只有指定BOM结构识别无名编码列', async () => {
  const app = loadApp(), f = fixtures();
  f.demand=record([['单位','需求数量','规格型号','物料名称','物料编码'],['根',1.25,'2.5m','弹簧线','0001']], '显式表头');
  let rows=await build(app,f); assert.equal(rows[0].oaMaterialCode,'0001'); assert.equal(rows[0].quantityNumber,1.25); assert.equal(rows.importNotes.length,0);
  f.demand=record([['序号','','物料名称','需求数量','单位'],[1,'0001','未知表头',2,'个']]);
  rows=await build(app,f);assert.equal(rows[0].oaMaterialCode,'');assert.equal(rows[0].materialCodeValid,'否');
  f.demand=record([['序号','','内容'],[1,'0001','无数量表头']]);await assert.rejects(build(app,f),/电控部门订单/);
});

test('电控先匹配OA原码，再用正确码补充，多候选不任取，重复需求逐行保留',async()=>{
  const app=loadApp(), rows=await build(app,fixtures([[1,'0001','甲','',1,'个'],[2,'0001','甲','',2,'个'],[3,'0003','丙','',3,'个'],[4,'0004','丁','',4,'个']]));
  assert.equal(rows.length,4);assert.notEqual(rows[0].rowId,rows[1].rowId);
  assert.equal(rows[0].supplierShortName,'供应商甲');assert.equal(rows[0].buyer,'李奇');
  assert.equal(rows[2].materialCode,'0003');assert.equal(rows[2].supplierShortName,'正确码补充供应商');
  assert.equal(rows[3].supplierShortName,'');assert.equal(rows[3].buyer,'');assert.equal(rows[3].materialCodeValid,'待核对');
});

test('电控数量保留零值与原精度，负数异常和公式无有效结果阻止下载，不误作空白跳过',async()=>{
  const app=loadApp();app.context.rows=await build(app,fixtures([[1,'0001','甲','',0,'个'],[2,'0002','乙','',-1,'个'],[3,'0003','丙','','abc','个'],[4,'0004','丁','',1.2345,'个'],[5,'0005','戊','','','个'],[6,'0006','己','','','个']], sheet=>{
    sheet.E6.z='0';sheet.E7={t:'e',v:23,f:'1/0'};sheet.E8={t:'n',f:'1+2'};
  }));
  app.run('state.demandRows=rows');assert.equal(app.context.rows.length,6);assert.equal(app.context.rows.skippedRows.length,0);
  assert.equal(app.context.rows[0].quantityNumber,0);assert.equal(app.context.rows[3].quantityNumber,1.2345);
  assert.equal(app.run('b2bValidationIssues().filter(i=>i.field==="quantity").length'),4);
  assert.equal(app.run('rows[4].quantity'), '#公式结果异常');assert.equal(app.run('rows[5].quantity'), '#公式结果异常');
});

test('电控五项跨行补空、编码重查、交期及规格单位手填保留，重新上传清空编辑',async()=>{
  const app=loadApp();app.context.rows=await build(app,fixtures([[1,'0001','甲','14.8V',1,'个'],[2,'0001','甲','24V',2,'pcs']]));
  app.run('state.demandRows=rows'); app.context.id=app.context.rows[0].rowId;
  app.run('applyB2bEdit(id,"specification","手填规格");applyB2bEdit(id,"unit","套");applyB2bEdit(id,"supplierDeliveryDate","2026-12-20");applyB2bEdit(id,"supplierRemarks","先发一半");applyB2bEdit(id,"businessUnit","原事业部")');
  app.run('applyB2bBulk({businessUnit:"批量事业部",applicant:"测试申请人",purchaseEntity:"测试主体",oaProcessNo:"OA-TEST",requiredReadyDate:"2026-12-30"})');
  assert.equal(app.context.rows[0].businessUnit,'原事业部');assert.equal(app.context.rows[1].businessUnit,'批量事业部');
  app.run('applyB2bEdit(id,"materialCode","0002")');
  assert.equal(app.context.rows[0].buyer,'徐英');assert.equal(app.context.rows[0].specification,'手填规格');assert.equal(app.context.rows[0].unit,'套');
  assert.equal(app.context.rows[0].supplierDeliveryDate,'2026-12-20');assert.equal(app.context.rows[0].supplierRemarks,'先发一半');
  assert.equal(app.context.rows[1].materialCode,'0001');assert.equal(app.context.rows[1].applicant,'测试申请人');
  app.run('saveCategoryView();invalidateSlot("demand-electronic")');assert.equal(app.run('state.demandRows.length'),0);assert.equal(app.run('Object.keys(state.b2bBulkValues).length'),0);
});

test('共享维度刷新电控不合并，手填字段随来源行保留',async()=>{
  const app=loadApp();app.context.records=fixtures([[1,'0001','甲','',1,'个'],[2,'0002','乙','',2,'个']]);
  app.run('state.records=new Map(Object.values(records).map(r=>[r.id,r]))');await app.run('refreshDemandDashboard()');
  app.run('applyB2bEdit(state.demandRows[0].rowId,"supplierRemarks","第一条");applyB2bEdit(state.demandRows[1].rowId,"supplierRemarks","第二条")');
  app.context.updated=record([['备货OA物料编码','正确物料编码','采购下单人','供应商简称'],['0001','0001','徐英','新甲'],['0002','0001','徐英','新甲']], '产品线明细','file-2');
  app.run('state.records.set("file-2",updated)');await app.run('refreshDemandDashboard({preserveEdits:true})');
  assert.deepEqual(Array.from(app.run('state.demandRows'), r=>[r.materialCode,r.supplierRemarks]),[['0001','第一条'],['0001','第二条']]);
});

test('电控按表头读取采购订单号，保留前导零，不混用 OA 备货号',async()=>{
  const app=loadApp(),f=fixtures();
  const source=[['采购订单号','物料编码','数量','供应商备注'],['000013','0001',1,'第一批']];
  f.demand=record(source);
  const [first]=await build(app,f);
  assert.equal(first.purchaseOrderNo,'000013');assert.equal(first.oaProcessNo,'');
  f.demand=record([['采购单订单号',...source[0].slice(1),'0A备货号'],[...source[1],'OA-01']]);
  const [second]=await build(app,f);
  assert.equal(second.purchaseOrderNo,'000013');assert.equal(second.oaProcessNo,'OA-01');
  assert.equal(second.supplierRemarks,'第一批');
});

test('电控预览和两种导出均为23列，第二列为是否新加坡公司下单，交期后仅一列采购单订单号，保留手填文本及空白',async()=>{
  const app=loadApp();app.context.rows=await build(app,fixtures([[1,'0001','甲','14.8V',1.2345,'pcs'],[2,'0002','乙','M2.5*5',0,'个']]));
  app.run('state.demandRows=rows;applyB2bEdit(rows[0].rowId,"supplierDeliveryDate","2026-12-20")');
  app.run('applyB2bEdit(rows[0].rowId,"supplierRemarks","分两次送");applyB2bEdit(rows[0].rowId,"purchaseOrderNo","000123")');
  const preview=Array.from(app.run('getPreviewColumns()'),c=>c.label);
  assert.equal(preview[1],'是否新加坡公司下单');
  assert.deepEqual(preview.slice(15,19),['供应商反馈交期','供应商备注','采购订单号','要求货好时间']);
  assert.equal(preview.filter(h=>h==='采购订单号').length,1);
  assert.match(app.run('renderDemandTableRow(rows[0])'),/data-b2b-field="purchaseOrderNo"[^>]*value="000123"/);
  for(const split of [false,true]){
    const {workbook,sheetShapes}=app.run(`buildDetailWorkbook(rows,${split},ELECTRONIC_COLUMNS)`);
    const book=X.read(X.write(workbook,{type:'buffer',bookType:'xlsx'}),{cellNF:true});
    assert.equal(book.SheetNames.length,1);
    for(const [index,name] of book.SheetNames.entries()){
      const sheet=book.Sheets[name],data=X.utils.sheet_to_json(sheet,{header:1,defval:''});
      assert.equal(data[0].length,23);assert.equal(data[0][9],'规格型号');assert.equal(data[0][11],'单位');
      assert.deepEqual(data[0],[...preview.slice(0,16),'采购单订单号','供应商备注',...preview.slice(18)]);
      assert.equal(sheet['!autofilter'].ref,`A1:W${data.length}`);
      assert.equal(sheetShapes[index].electronic,true);assert.equal(sheetShapes[index].columnCount,23);
      assert.deepEqual(Array.from(sheetShapes[index].columns.slice(15,18),c=>c.key),['supplierDeliveryDate','purchaseOrderNo','supplierRemarks']);
      for(let r=2;r<=data.length;r++){
        assert.equal(sheet[`G${r}`].t,'s');assert.equal(sheet[`K${r}`].z,'0');
        assert.equal(sheet[`R${r}`].v,r===2?'分两次送':'');
        assert.equal(sheet[`Q${r}`].v,r===2?'000123':'');assert.equal(sheet[`Q${r}`].t,'s');assert.equal(sheet[`Q${r}`].z,'@');
        assert.equal(sheet[`Q${r}`].f,undefined);
        assert.equal(sheet[`T${r}`].t,'n');assert.equal(sheet[`T${r}`].z,'0.00');
        if(sheet[`G${r}`].v==='0001'){
          assert.equal(sheet[`J${r}`].v,'14.8V');assert.equal(sheet[`L${r}`].v,'pcs');
          assert.equal(sheet[`K${r}`].v,1.2345);assert.equal(sheet[`U${r}`].v,30);assert.equal(sheet[`U${r}`].z,'0.00');
          assert.equal(X.SSF.format('yyyy-mm-dd',sheet[`P${r}`].v),'2026-12-20');assert.equal(sheet[`P${r}`].t,'n');assert.equal(sheet[`P${r}`].f,undefined);
        }else{
          assert.equal(sheet[`K${r}`].v,0);assert.equal(sheet[`U${r}`].v,'20天');
          assert(sheet[`P${r}`].f.includes(`O${r}`));assert(!sheet[`P${r}`].f.includes('!'));
        }
      }
    }
    assert.equal(app.run('B2B_COLUMNS.some(c=>c.key==="purchaseOrderNo")'),false);
    assert.equal(app.run('detailExportStyle(2,"electronicNumber")'),'6');
    assert.match(app.run('buildDetailWorkbookStylesXml()'), /numFmtId="2"/);
  }
});
