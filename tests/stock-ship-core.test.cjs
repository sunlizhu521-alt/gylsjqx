const test = require('node:test'), assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const C = require('../stock-ship-core.js');
const stockHeaders = ['事业部','申请人','OA备货流程号','采购单订单号','正确物料编码','SKU','物料名称','数量'];
const shipHeaders = ['部门','运营','店铺','商品品号-数字-必填','公司SKU-必填','中文名称','发货数量'];
const stockRow = ['海外事业一部','张三','MDST-WCBH20261022001','CGDD00001','00123','SKU-01','测试商品',12];
const shipRow = ['海外事业一部','张三','店铺甲','00123','SKU-01','测试商品',12];
const shipPath = '发货文件夹/MDST-KJFHWC20261127001-temu业务部-11月27-美国发货.xlsx';
function book(sheets) { const b = X.utils.book_new(); for (const [name,rows] of sheets) X.utils.book_append_sheet(b,X.utils.aoa_to_sheet(rows),name); return b; }
function stock(rows = [stockRow], name = '汇总') { return book([[name,[stockHeaders,...rows]]]); }
function ship(rows = [shipRow], name = ' 发货数量&动销（PMC需要）') { return book([[name,[['商品信息'],shipHeaders,...rows]]]); }
const readStock = b => C.read(b,'stock',{path:'备货文件夹/样表.xlsx'});
const readShip = (b,options = {}) => C.read(b,'ship',{path:shipPath,...options});

test('固定两类8列及月份仅用于文件名', () => {
  assert.deepEqual(C.HEADERS.stock,['事业部','运营','备货OA号','金蝶采购单','物料编码','SKU','名称','数量']);
  assert.deepEqual(C.HEADERS.ship,['事业部','运营','发货OA号','店铺','物料编码','SKU','名称','数量']);
  assert.equal(C.filename('2026-11'),'2026年11月备货&发货数据.xlsx');
  assert.equal(readStock(stock()).rows[0][2],'MDST-WCBH20261022001');
  for (const value of ['2026-13','2026-1','','2026/11']) assert.throws(() => C.filename(value),/年月/);
});
test('备货优先汇总，排除人员副本，保留汇总采购单号', () => {
  const blankOrder = [...stockRow]; blankOrder[3] = '';
  const b = book([['李奇',[stockHeaders,blankOrder]],[' 汇总 ',[stockHeaders,stockRow]]]);
  assert.deepEqual(C.discover(b,'stock'),{candidates:[' 汇总 '],selectedNames:[' 汇总 '],needsChoice:false});
  const result = readStock(b); assert.deepEqual(result.rows,[stockRow]); assert.equal(result.sources[0].sheet,' 汇总 ');
});
test('无汇总时合并人员明细并保留工作表和原行顺序', () => {
  const second = [...stockRow]; second[7] = 3;
  const b = book([['李奇',[stockHeaders,stockRow]],['说明',[['这是说明']]],['徐英',[stockHeaders,second]]]);
  assert.deepEqual(C.discover(b,'stock').selectedNames,['李奇','徐英']);
  const result = readStock(b); assert.deepEqual(result.rows.map(r=>r[7]),[12,3]); assert.deepEqual(result.sources.map(s=>[s.sheet,s.row]),[['李奇',2],['徐英',2]]);
});
test('多个汇总和发货候选不默认第一张，选择后仅读选中表', () => {
  for (const [kind,b,chosen] of [
    ['stock',book([['汇总',[stockHeaders,stockRow]],['汇总表',[stockHeaders,stockRow]]]),'汇总表'],
    ['ship',book([['发货数量&动销',[shipHeaders,shipRow]],['发货数量&动销（PMC需要）',[shipHeaders,shipRow]]]),'发货数量&动销（PMC需要）']
  ]) {
    assert.equal(C.discover(b,kind).needsChoice,true);
    assert.equal(C.read(b,kind,{path:shipPath}).errors.length,1);
    const result = C.read(b,kind,{path:shipPath,sheetNames:[chosen]}); assert.equal(result.rows.length,1); assert.deepEqual(result.errors,[]);
    assert.equal(C.read(b,kind,{path:shipPath,sheetNames:['不存在']}).rows.length,0);
  }
});
test('发货兼容表名前空格和后缀，第2行表头及部门别名，仅读指定sheet', () => {
  const b = ship(); X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([shipHeaders,shipRow]),'发货计划信息');
  const result = readShip(b);
  assert.deepEqual(result.rows,[['海外事业一部','张三','MDST-KJFHWC20261127001','店铺甲','00123','SKU-01','测试商品',12]]);
  assert.deepEqual(result.errors,[]); assert.equal(result.sources[0].row,3);
  assert.throws(()=>C.discover(book([['其他',[shipHeaders,shipRow]]]),'ship'),/未找到/);
});
test('按表头定位不同列位置，兼容运营/采购订单号/名称，并优先正确物料码', () => {
  const headers=['数量','名称','SKU','物料编码','正确物料编码','采购订单号','运营','备货OA号','事业部','备货OA的物料编码'];
  const b=book([['李奇',[headers,[12,'测试商品','SKU-01','旧编码','','CGDD00001','张三','OA001','事业部甲','原编码']]]]);
  const result=readStock(b); assert.deepEqual(result.rows,[['事业部甲','张三','OA001','CGDD00001','','SKU-01','测试商品',12]]);
  assert.match(result.warnings.join('\n'),/物料编码为空/);
});
test('表头缺失、重复表头和无效选表明确报错，不跳过有问题的人员表', () => {
  const badHeaders = stockHeaders.slice(0,-1);
  const b = book([['李奇',[stockHeaders,stockRow]],['徐英',[badHeaders,stockRow.slice(0,-1)]]]);
  assert.throws(()=>C.discover(b,'stock'),/徐英.*缺少列 数量/);
  assert.match(readStock(b).errors.join('\n'),/备货文件夹\/样表.xlsx.*徐英/);
  const duplicate = stock(); duplicate.Sheets.汇总.I1={t:'s',v:'数量'};
  assert.throws(()=>C.discover(duplicate,'stock'),/重复表头 数量/);
  assert.throws(()=>C.discover(book([['汇总',[['任意文字']]],['李奇',[stockHeaders,stockRow]]]),'stock'),/汇总.*找不到/);
});
test('发货OA优先文件名，再使用最近的含号父目录', () => {
  for (const [path,expected] of [
    ['MDST-KJFHWC20260101001/MDST-KJFHWC20261127001-发货.xlsx','MDST-KJFHWC20261127001'],
    ['根目录/MDST-KJFHWC20260101001/MDST-KJFHWC20261127001/发货.xlsx','MDST-KJFHWC20261127001'],
    ['根目录\\MDST-KJFHWC20261127001\\发货.xlsx','MDST-KJFHWC20261127001'],
    ['mdst-kjfhwc20261127001.xlsx','MDST-KJFHWC20261127001']
  ]) assert.equal(readShip(ship(),{path}).rows[0][2],expected);
});
test('缺失和多个OA需处理，可手填唯一编号或明确留空', () => {
  for (const path of ['发货.xlsx','MDST-KJFHWC20261127001-MDST-KJFHWC20261127002.xlsx']) {
    const result=readShip(ship(),{path}); assert.equal(result.needsOA,true); assert.equal(result.rows.length,1); assert.equal(result.rows[0][2],''); assert(result.errors.length);
    const fixed=readShip(ship(),{path,oaOverride:'MDST-KJFHWC20261127003'}); assert.equal(fixed.needsOA,false); assert.equal(fixed.rows[0][2],'MDST-KJFHWC20261127003'); assert.deepEqual(fixed.errors,[]);
    const blank=readShip(ship(),{path,allowBlankOA:true}); assert.equal(blank.needsOA,false); assert.equal(blank.rows[0][2],''); assert.match(blank.warnings.join('\n'),/已确认留空/); assert.deepEqual(blank.errors,[]);
  }
  assert.equal(readShip(ship(),{oaOverride:'任意文字'}).needsOA,true);
  assert.equal(readShip(ship(),{oaOverride:'MDST-KJFHWC001 MDST-KJFHWC002'}).needsOA,true);
});
test('数量保留空白、零、小数和负值，格式化文本转数值，不去重重复行', () => {
  const quantities = ['',0,1.2345,-2,'1,200.50','０．５'];
  const result=readStock(stock(quantities.map(q=>[...stockRow.slice(0,7),q]).concat([stockRow,stockRow])));
  assert.deepEqual(result.rows.map(r=>r[7]),['',0,1.2345,-2,1200.5,.5,12,12]); assert.deepEqual(result.errors,[]);
  assert.match(result.warnings.join('\n'),/数量为空/);
});
test('数量异常和必要字段公式异常准确提示来源，不把错误当成零', () => {
  for (const q of ['待定','3,40',true,Infinity,NaN]) {
    const b=stock(); b.Sheets.汇总.H2={t:typeof q==='boolean'?'b':typeof q==='number'?'n':'s',v:q};
    assert.match(readStock(b).errors.join('\n'),/第2行（数量）/);
  }
  for (const cell of [{t:'n',f:'SUM(A1:A2)'},{t:'e',v:23,f:'BAD()'},{t:'z',f:'A1'}]) {
    const b=stock(); b.Sheets.汇总.E2=cell;
    assert.match(readStock(b).errors.join('\n'),/汇总!E2.*物料编码/);
  }
  const b=stock(); b.Sheets.汇总.H2={t:'n',f:'30*6',v:180}; assert.equal(readStock(b).rows[0][7],180);
});
test('日期数值和Date对象不能作为数量导入', () => {
  for (const cell of [{t:'n',v:46000,z:'yyyy-mm-dd'},{t:'d',v:new Date('2026-11-01T00:00:00Z')}]) {
    const b=stock(); b.Sheets.汇总.H2=cell;
    assert.match(readStock(b).errors.join('\n'),/数量不是有效数值/);
  }
});
test('前导零按文本或数字格式保存，业务文本仅去外围空白', () => {
  const b=stock(); b.Sheets.汇总.E2={t:'n',v:123,z:'000000'}; b.Sheets.汇总.F2={t:'s',v:' SKU 001 '};
  b.Sheets.汇总.D2={t:'s',v:'0000123'};
  const result=readStock(b); assert.equal(result.rows[0][4],'000123'); assert.equal(result.rows[0][5],'SKU 001'); assert.equal(result.rows[0][3],'0000123');
});
test('空白行和格式尾部忽略，明确合计不重复计入，名称为合计的业务行保留', () => {
  const total=['合计','','','','','','',24], named=[...stockRow]; named[6]='合计';
  const b=stock([stockRow,[],total,named]); b.Sheets.汇总.XFD1048576={t:'z',s:{}}; b.Sheets.汇总['!ref']='A1:XFD1048576';
  b.Sheets.汇总.J3={t:'e',f:'BAD()',v:23}; const before=JSON.stringify(b);
  const result=readStock(b); assert.equal(result.rows.length,2); assert.equal(result.rows.reduce((s,r)=>s+r[7],0),24); assert.match(result.warnings.join('\n'),/第4行.*忽略明确合计/); assert.equal(JSON.stringify(b),before); assert.deepEqual(result.errors,[]);
});
test('店铺空白保留，不能用虚拟仓补填', () => {
  const row=[...shipRow]; row[2]=''; const b=ship([row]); b.Sheets[b.SheetNames[0]].H2={t:'s',v:'虚拟仓'}; b.Sheets[b.SheetNames[0]].H3={t:'s',v:'虚拟仓A'};
  const result=readShip(b); assert.equal(result.rows[0][3],''); assert.match(result.warnings.join('\n'),/店铺为空/); assert.deepEqual(result.errors,[]);
});
test('文件夹过滤仅接受xls/xlsx，忽略隐藏目录和临时锁文件', () => {
  for (const name of ['备货/子目录/a.xlsx','发货\\a.XLS']) assert.equal(C.eligiblePath(name),true);
  for (const name of ['备货/.DS_Store','备货/~$a.xlsx','备货/.隐藏/a.xlsx','备货/a.pdf','备货/a.xlsx.tmp','']) assert.equal(C.eligiblePath(name),false);
});
test('真实序列化读取有效公式缓存，缺失字符串公式缓存不能变成有效空白', async () => {
  const b=stock(); b.Sheets.汇总.H2={t:'n',f:'30*6',v:180};
  const input=X.write(b,{type:'array',bookType:'xlsx'}),loaded=await C.readBook(input); assert.equal(readStock(loaded).rows[0][7],180);
  const zip=await Zip.loadAsync(input); let xml=await zip.file('xl/worksheets/sheet1.xml').async('string');
  xml=xml.replace(/<c\b[^>]*r="H2"[^>]*>[\s\S]*?<\/c>/,'<c r="H2" t="str"><f>30*6</f></c>'); zip.file('xl/worksheets/sheet1.xml',xml);
  const missing=await C.readBook(await zip.generateAsync({type:'uint8array'})); assert.match(readStock(missing).errors.join('\n'),/H2.*公式缺少有效计算结果/);
});
test('numeric/string公式的空v节点是缺少缓存，明确空字符串结果仍保留空白', async () => {
  for (const attrs of ['', ' t="n"',' t="str"',' t="inlineStr"']) {
    const zip=await Zip.loadAsync(X.write(stock(),{type:'array',bookType:'xlsx'}));
    const xml=await zip.file('xl/worksheets/sheet1.xml').async('string');
    zip.file('xl/worksheets/sheet1.xml',xml.replace(/<c\b[^>]*r="H2"[^>]*>[\s\S]*?<\/c>/,'<c r="H2"'+attrs+'><f>1+1</f><v/></c>'));
    const b=await C.readBook(await zip.generateAsync({type:'uint8array'}));
    assert.match(readStock(b).errors.join('\n'),/H2.*公式缺少有效计算结果/);
  }
  const zip=await Zip.loadAsync(X.write(stock(),{type:'array',bookType:'xlsx'}));
  const xml=await zip.file('xl/worksheets/sheet1.xml').async('string');
  zip.file('xl/worksheets/sheet1.xml',xml.replace(/<c\b[^>]*r="H2"[^>]*>[\s\S]*?<\/c>/,'<c r="H2" t="str"><f>IF(A1=1,&quot;&quot;,&quot;&quot;)</f><v></v></c>'));
  const b=await C.readBook(await zip.generateAsync({type:'uint8array'})), result=readStock(b);
  assert.deepEqual(result.errors,[]);assert.equal(result.rows[0][7],'');assert.match(result.warnings.join('\n'),/数量为空/);
});
