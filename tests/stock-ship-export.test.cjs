const test = require('node:test'), assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const Core = require('../stock-ship-core.js'), Export = require('../stock-ship-export.js');
const fixture = () => ({
  stock:{rows:[['海外事业一部','运营甲','MDST-WCBH20261103001','CGDD000012','001234','000-SKU','=名称文本',1234.56789],['国内事业部','运营乙','000123','','000000','',null,0],['国内事业部','运营乙','000123','','000000','',null,0]]},
  ship:{rows:[['全球招商事业部','运营丙','MDST-KJFHWC20261127001','','001234','SKU甲','样例产品',100],['海外事业二部','','','','','',null,null]]}
});
async function unpack(result) {
  const bytes = await Export(result);
  assert(bytes instanceof Uint8Array);
  return {book:X.read(bytes,{type:'array',cellNF:true,cellStyles:true}),zip:await Zip.loadAsync(bytes)};
}

test('两张8列表完整重读，原顺序和重复记录保留，文本编号及数值精度不变', async () => {
  const result = fixture(), snapshot = JSON.stringify(result), {book,zip} = await unpack(result);
  assert.deepEqual(book.SheetNames,['备货数据','发货数据']);
  for (const [key,name] of [['stock','备货数据'],['ship','发货数据']]) {
    const s=book.Sheets[name];
    assert.deepEqual(X.utils.sheet_to_json(s,{header:1,defval:'',raw:true}),[Core.HEADERS[key],...result[key].rows.map(r=>r.map(v=>v??''))]);
    assert.equal(s['!ref'],`A1:H${result[key].rows.length+1}`);
    assert.equal(s['!autofilter'].ref,s['!ref']);
    assert.equal(s.I1,undefined);assert.equal(s['A'+(result[key].rows.length+2)],undefined);
    assert.equal(s.E2.t,'s');assert.equal(s.E2.v,'001234');assert.equal(s.E2.z,'@');
    assert.equal(s.H2.t,'n');assert.equal(s.H2.z,'0.00');assert(!s.H2.w.includes(','));
  }
  const s=book.Sheets.备货数据;
  assert.equal(s.H2.v,1234.56789);assert.equal(s.H2.w,'1234.57');assert.equal(s.H3.v,0);assert.equal(s.H3.w,'0.00');
  assert.equal(s.G2.v,'=名称文本');assert.equal(s.G2.f,undefined);assert.equal(book.Sheets.发货数据.H3.v,'');
  assert.equal(JSON.stringify(result),snapshot);
  assert(!Object.keys(zip.files).some(p=>p.startsWith('xl/tables/')));
});

test('蓝色表头、白色正文、深灰边框、居中、冻结和无条件普通筛选覆盖两张表', async () => {
  const {book,zip}=await unpack(fixture()),styles=await zip.file('xl/styles.xml').async('string');
  const xfs=styles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
  assert.equal((styles.match(/<sz val="11"\/>/g)||[]).length,2);
  for(const style of ['thin','hair'])for(const side of ['left','right','top','bottom'])assert.match(styles,new RegExp(`<${side} style="${style}"><color rgb="FF404040"/>`));
  for(let i=1;i<=2;i++) {
    const s=book.Sheets[book.SheetNames[i-1]],xml=await zip.file(`xl/worksheets/sheet${i}.xml`).async('string');
    assert.match(xml,/<pane ySplit="1" topLeftCell="A2"[^>]*state="frozen"/);
    assert.doesNotMatch(xml,/<filterColumn|hidden="|<tableParts|<f[\s>]/);
    for(const cell of xml.match(/<c\b[^>]+>/g)) {
      const address=cell.match(/\br="([A-Z]+)(\d+)"/),header=address[2]==='1',xf=xfs[Number(cell.match(/\bs="(\d+)"/)[1])];
      assert.match(xf,new RegExp(`borderId="${header?1:2}"`));
      assert.match(xf,new RegExp(`fillId="${header?3:2}"`));
      assert.match(xf,/horizontal="center" vertical="center"/);
      if(header)assert.match(xf,/wrapText="0"/);
    }
    assert.equal(s.A1.s.fgColor.rgb,'315B9D');assert.equal(s.A2.s.fgColor.rgb,'FFFFFF');
    assert.equal(s['!cols'].length,8);assert(s['!cols'].every(c=>c.wch>=12));
  }
});

test('空结果仍有两张表头、筛选和冻结，不创建额外空白行列', async () => {
  const {book,zip}=await unpack({stock:{rows:[]},ship:{rows:[]}});
  for(let i=0;i<2;i++) {
    const s=book.Sheets[book.SheetNames[i]],xml=await zip.file(`xl/worksheets/sheet${i+1}.xml`).async('string');
    assert.equal(s['!ref'],'A1:H1');assert.equal(s['!autofilter'].ref,'A1:H1');assert.equal(s.A2,undefined);assert.equal(s.I1,undefined);
    assert.equal((xml.match(/<c\b/g)||[]).length,8);assert.match(xml,/state="frozen"/);
  }
});

test('列宽按内容增长，超出Excel列宽上限或显式分行时保留内容并调整行高', async () => {
  const data=fixture(),long='超长产品名称'.repeat(70);
  data.stock.rows[0][6]=long;data.ship.rows[0][6]='第一行\n第二行';
  const {book,zip}=await unpack(data),s=book.Sheets.备货数据;
  assert.equal(s.G2.v,long);assert(s['!cols'][6].wch>=240);assert(s['!cols'][6].width<=255);
  assert(s['!cols'][2].wch>20);assert.equal(book.Sheets.发货数据.G2.v,'第一行\n第二行');
  for(let i=1;i<=2;i++) {
    const xml=await zip.file(`xl/worksheets/sheet${i}.xml`).async('string');
    assert.match(xml,/<c\b[^>]*r="G2"[^>]*s="4"/);
    assert(Number(xml.match(/<row\b[^>]*r="2"[^>]*\bht="([^"]+)"/)[1])>26);
  }
});

test('异常数量或列数明确拒绝，不能把缺失数据默认为零', async () => {
  for(const value of [NaN,Infinity,'100',{},true]) {
    const data=fixture();data.stock.rows[0][7]=value;
    await assert.rejects(Export(data),/备货数据!H2 数量异常/);
  }
  const data=fixture();data.ship.rows[0].push('额外列');
  await assert.rejects(Export(data),/必须为 8 列/);
  await assert.rejects(Export({errors:['读取失败']}),/不能导出/);
});
