const test = require('node:test'), assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const C = require('../shipping-forecast-core.js'), Export = require('../shipping-forecast-export.js');
const {fixture, book} = require('./helpers/shipping-forecast-fixture.cjs');
const parse = books => Object.fromEntries(Object.entries(books).map(([kind, b]) => [kind, C.parse(b, kind, kind + '.xlsx')]));
const result = books => C.calculate(parse(books || fixture()));

test('发货预估：保留原行及数量，多供应商、多编码不拆行，零数量和预退市保留', () => {
  const r = result(), source = fixture().forecast.Sheets.Sheet1;
  assert.equal(r.rows.length, 45);
  assert.deepEqual(r.headers.slice(10,18), ['11月自采','11月外采','12月自采','12月外采','1月自采','1月外采','2月自采','2月外采']);
  for (let i = 0; i < r.rows.length; i++) for (let c = 0; c < 8; c++) assert.equal(r.rows[i].values[c+10], source[X.utils.encode_cell({r:i+3,c:c+8})].v);
  assert.deepEqual(r.rows[0].pairs.map(p => [p.buyer,p.short]), [['徐英','甲'],['李奇','乙']]);
  assert.equal(r.rows[2].pairs.length, 1);
  assert.equal(r.rows[2].values[4], '0003\n0004');
  assert.match(r.rows[0].values.at(-1), /不按供应商分摊/);
});
test('发货预估：原分类优先，空白补齐，一致多编码合并，冲突或缺失不猜测', () => {
  const r = result();
  assert.equal(r.rows[0].line, '原产品线'); assert.equal(r.rows[0].series, '原系列');
  assert.equal(r.rows[1].line, '护理床'); assert.equal(r.rows[1].series, 'E61');
  assert.equal(r.rows[2].line, '护理床'); assert.equal(r.rows[2].series, 'E61');
  assert.equal(r.rows[4].line, ''); assert.equal(r.rows[4].series, '');
  assert.match(r.rows[4].values.at(-1), /多个候选/);
  assert.match(r.rows[3].values.at(-1), /9999：分工表未匹配/);
  assert.equal(r.rows[3].line, '原产品线');
});
test('发货预估：按真实分工配对筛选，不产生跟单员和供应商的笛卡尔积', () => {
  const r = result();
  assert.equal(C.filter(r, {buyer:'徐英',short:'乙'}).length, 0);
  assert.equal(C.filter(r, {buyer:'徐英',short:'甲'}).length, 43);
  assert.equal(C.filter(r, {buyer:'李奇',short:'乙',line:'原产品线',series:'原系列'}).length, 41);
  assert.equal(C.filter(r, {buyer:C.MISSING}).length, 1);
  assert.equal(C.filter(r, {line:C.MISSING}).length, 1);
  assert.deepEqual(C.options(r, 'buyer'), ['李奇','邢芳芳','徐英',C.MISSING].sort((a,b)=>a===C.MISSING?1:b===C.MISSING?-1:a.localeCompare(b,'zh-CN')));
});
test('发货预估：读取实际单元格值，错误日期格式不损坏文本；保留隐藏行，忽略末尾空白格式', () => {
  const books = fixture(6), s = books.forecast.Sheets.Sheet1;
  s['!rows'] = []; s['!rows'][3] = {hidden:true}; s['!autofilter'] = {ref:'A3:P9'};
  s.XFD1048576 = {t:'z',z:'0.00'}; s['!ref'] = 'A1:XFD1048576';
  const r = result(books);
  assert.equal(r.rows.length, 6); assert.equal(r.rows[1].line, '护理床');
  assert.equal(r.rows[0].values[4], '0001');
});
test('发货预估：有效公式缓存取固定值，空数量不变成零，文本数值转换且不舍入', () => {
  const books = fixture(1), s = books.forecast.Sheets.Sheet1;
  s.I4 = {t:'n',v:-2.345678,f:'1-3.345678'}; s.J4 = {t:'s',v:'0.125'}; delete s.K4;
  const r = result(books);
  assert.equal(r.rows[0].values[10], -2.345678); assert.equal(r.rows[0].values[11], 0.125); assert.equal(r.rows[0].values[12], null);
});
test('发货预估：缺表头、重复月份、异常数量、错误及未计算公式给出定位信息', () => {
  assert.throws(() => C.parse(book([['其他'],['x']], 'Sheet1'), 'forecast'), /找不到表头/);
  for (const cell of [{t:'s',v:'abc'},{t:'n',v:Infinity},{t:'e',v:7},{t:'n',f:'1+1'}]) {
    const books = fixture(1); books.forecast.Sheets.Sheet1.I4 = cell;
    assert.throws(() => result(books), /第 4 行/);
  }
  const books = fixture(1); books.forecast.Sheets.Sheet1.K2.v = 11;
  assert.throws(() => result(books), /重复月份/);
  delete books.forecast.Sheets.Sheet1.I2;
  assert.throws(() => result(books), /缺少明确月份/);
});
test('发货预估：空编码仍保留原行，部分关联缺失可筛出，不沿用不完整分类', () => {
  const books = fixture(3), s = books.forecast.Sheets.Sheet1;
  delete s.C4; s.C6.v = '0003\n9999';
  const r = result(books);
  assert.equal(r.rows.length, 3); assert.match(r.rows[0].values.at(-1), /物料编码为空/);
  assert.equal(C.filter(r,{buyer:C.MISSING}).length, 2);
  assert.equal(r.rows[2].line, ''); assert.equal(r.rows[2].series, '');
});
test('发货预估导出：固定值、完整筛选集、原始精度、普通范围筛选、冻结表头及无残留格式', async () => {
  const r = result(), filtered = C.filter(r, {buyer:'徐英',short:'甲'}), bytes = await Export(r, filtered);
  const book = X.read(bytes, {type:'array',cellNF:true}), s = book.Sheets.发货预估;
  assert.deepEqual(book.SheetNames,['发货预估']); assert.equal(s['!ref'],'A1:S44');
  assert.deepEqual(s['!autofilter'],{ref:'A1:S44'}); assert.equal(s.E2.t,'s'); assert.equal(s.E2.v,'0001');
  assert.equal(s.K3.t,'n'); assert.equal(s.K3.v,1.23456789); assert.equal(s.K3.z,'0.00');
  assert.equal(s.K2.v,0); assert.equal(s.K2.w,'0.00');
  assert(!Object.values(s).some(c=>c?.f));
  const zip=await Zip.loadAsync(bytes), xml=await zip.file('xl/worksheets/sheet1.xml').async('string'), styles=await zip.file('xl/styles.xml').async('string');
  assert.match(xml, /<pane ySplit="1"/); assert.doesNotMatch(xml,/hidden="1"|<filterColumn|<tableParts/);
  assert.match(styles,/horizontal="center" vertical="center" wrapText="1"/);
  assert.match(styles,/borderId="1"/); assert(!Object.keys(zip.files).some(k=>k.startsWith('xl/tables/')));
  await assert.rejects(Export(r,[]),/没有可下载/);
  const invalid=result(fixture(1)); invalid.rows[0].values[10]=NaN;
  await assert.rejects(Export(invalid),/数量异常/);
});
