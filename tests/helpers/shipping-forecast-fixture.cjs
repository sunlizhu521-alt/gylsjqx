const X = require('../../vendor/xlsx.full.min.js');
function book(rows, name) { const b = X.utils.book_new(); X.utils.book_append_sheet(b, X.utils.aoa_to_sheet(rows), name); return b; }
function fixture(count = 45) {
  const data = Array.from({length:count}, (_, i) => ['部门0001', '合成事业部', '0001', '合成产品' + (i + 1), '原系列', '国内', i === 0 ? '预退市' : '', '原产品线', i === 0 ? 0 : 1.23456789, 20, 30, 40, 50, 60, 70, 80]);
  if (data[1]) { data[1][2] = '0002'; data[1][4] = ''; data[1][7] = ''; }
  if (data[2]) { data[2][2] = '0003\n0004'; data[2][4] = ''; data[2][7] = ''; }
  if (data[3]) data[3][2] = '9999';
  if (data[4]) { data[4][2] = '0006\n0007'; data[4][4] = ''; data[4][7] = ''; }
  if (data[5]) data[5].fill(0, 8);
  const forecast = book([
    ['原表说明：预退市，不是生产计划'],
    [null,null,null,null,null,null,null,null,11,null,12,null,1,null,2],
    ['事业部+物料编码','事业部','物料编码','产品名称','系列','规格','是否退市','产品线','自采','外采','自采','外采','自采','外采','自采','外采'],
    ...data
  ], 'Sheet1');
  forecast.Sheets.Sheet1['!merges'] = [8,10,12,14].map(c => ({s:{r:1,c},e:{r:1,c:c+1}}));
  const division = book([
    ['正确物料编码','采购下单人','供应商','供应商简称'],
    ['0001','徐英','合成供应商甲','甲'], ['0001','李奇','合成供应商乙','乙'], ['0001','徐英','合成供应商甲','甲'],
    ['0002','徐英','合成供应商甲','甲'], ['0003','邢芳芳','合成供应商丙','丙'], ['0004','邢芳芳','合成供应商丙','丙'],
    ['0006','徐英','合成供应商甲','甲'], ['0007','徐英','合成供应商甲','甲']
  ], '产品线明细');
  const product = book([
    ['物料编码','销售产品线','销售系列'], ['0001','维度产品线','维度系列'], ['0002','护理床','E61'],
    ['0003','护理床','E61'], ['0004','护理床','E61'], ['0006','产品线甲','系列甲'], ['0007','产品线乙','系列乙']
  ], 'Dim-YL医疗器械商品分类');
  product.Sheets[product.SheetNames[0]].B3.z = 'm/d/yy';
  return {forecast, division, product};
}
module.exports = {fixture, book};
