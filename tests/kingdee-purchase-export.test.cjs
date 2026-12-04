const test = require('node:test'), assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js'), Zip = require('../vendor/jszip.min.js');
const Core = require('../kingdee-purchase-core.js'), Export = require('../kingdee-purchase-export.js');
const definitions = [['orders','采购订单汇总',13],['receipts','采购入库汇总',15],['deliveries','交付情况',20]];
const fixture = () => ({month:'2026-11',errors:[],warnings:[],
  orders:{rows:[['李奇','海外事业一部','运营甲','采购组织甲','供应商甲','000012','2026-10-31','001234','000-SKU','=名称文本',1234.56789,0,1234.56789],['','国内事业部','','','','','','000000','','名称',0,0,0]]},
  receipts:{rows:[['李奇','海外事业一部','运营甲','采购组织甲','供应商甲','000012','000013','2026-11-30','001234','000-SKU','名称','采购&交易入库仓','仓库甲',1234.56789,0]]},
  deliveries:{rows:[['李奇','海外事业一部','运营甲','采购组织甲','供应商甲','000012','000013','001234','000-SKU','名称','采购&交易入库仓','仓库甲','采购入库','2026-11-01','2026-11-30','2026-11-28',1234.56789,2,'逾期',''],['','','','','供应商乙','','000014','000000','','名称','','','内部交易入库','','2026-11-29','',0,'','待核对','订单未匹配，保留入库数量。']]}
});
async function unpack(result) {
  const bytes=await Export(result);assert(bytes instanceof Uint8Array);
  return {book:X.read(bytes,{type:'array',cellNF:true,cellStyles:true}),zip:await Zip.loadAsync(bytes),bytes};
}

test('三表整数显示、仓库名称和列序正确，编号前导零及数值精度保留', async()=>{
  const data=fixture(),snapshot=JSON.stringify(data),{book,zip}=await unpack(data);
  assert.deepEqual(book.SheetNames,definitions.map(d=>d[1]));
  for(const [key,name,count] of definitions){
    const s=book.Sheets[name];
    assert.deepEqual(X.utils.sheet_to_json(s,{header:1,raw:true})[0],Core.HEADERS[key]);
    assert.equal(s['!ref'],`A1:${X.utils.encode_col(count-1)}${data[key].rows.length+1}`);
    assert.equal(s['!autofilter'].ref,s['!ref']);
    assert.equal(s[X.utils.encode_col(count)+'1'],undefined);
    assert.equal(s['A'+(data[key].rows.length+2)],undefined);
  }
  const o=book.Sheets.采购订单汇总,r=book.Sheets.采购入库汇总,d=book.Sheets.交付情况;
  for(const sheet of [o,r,d]){assert.equal(sheet.A1.v,'创建人');assert.equal(sheet.A2.v,'李奇');assert.equal(sheet.A2.t,'s');assert.equal(sheet.A2.z,'@');assert.equal(sheet.E1.v,'供应商');assert.equal(sheet.E2.v,'供应商甲');}
  for(const cell of [o.F2,r.F2]){assert.equal(cell.v,'000012');assert.equal(cell.t,'s');assert.equal(cell.z,'@');}
  assert.equal(r.G2.v,'000013');assert.equal(r.G2.t,'s');assert.equal(r.G2.z,'@');
  assert.equal(o.H2.t,'s');assert.equal(o.H2.v,'001234');assert.equal(o.H2.z,'@');
  assert.equal(o.I2.v,'000-SKU');assert.equal(o.J2.v,'=名称文本');assert.equal(o.J2.f,undefined);
  assert.equal(r.O1.v,'内部交易入库数量');assert.equal(r.P1,undefined);assert.equal(r.P2,undefined);
  assert.equal(d.Q1.v,'入库数量');
  for(const cell of [o.K2,o.M2,r.N2,d.Q2]){
    assert.equal(cell.t,'n');assert.equal(cell.v,1234.56789);assert.equal(cell.z,'0');assert.equal(cell.w,'1235');
  }
  for(const cell of [o.L2,o.K3,r.O2,d.Q3]){assert.equal(cell.v,0);assert.equal(cell.w,'0');assert.equal(cell.z,'0');}
  assert.equal(r.M2.v,'仓库甲');assert.equal(r.M2.t,'s');assert.equal(d.L2.v,'仓库甲');assert.equal(d.L3.v,'');
  assert.equal(d.F2.v,'000012');assert.equal(d.G2.v,'000013');assert.equal(d.R2.v,2);assert.equal(d.R2.z,'0');assert.equal(d.R2.w,'2');
  assert.equal(d.R3.v,'');assert.equal(d.P3.v,'');assert.equal(JSON.stringify(data),snapshot);
  assert.equal(o.A3.v,'');assert.equal(o.A3.t,'s');assert.equal(d.A3.v,'');assert.equal(d.A3.t,'s');
  assert(!Object.keys(zip.files).some(p=>p.startsWith('xl/tables/')));
});

test('交付日期保存为真实Excel日期，显示yyyy-mm-dd，空白日期不变成零',async()=>{
  const {book,bytes}=await unpack(fixture()),s=book.Sheets.交付情况;
  for(const [address,value] of [['N2','2026-11-01'],['O2','2026-11-30'],['P2','2026-11-28'],['O3','2026-11-29']]){
    assert.equal(s[address].t,'n');assert.equal(s[address].z,'yyyy-mm-dd');assert.equal(s[address].w,value);
  }
  const dates=X.read(bytes,{type:'array',cellDates:true,cellNF:true}).Sheets.交付情况;
  assert.equal(dates.O2.t,'d');assert.equal(dates.O2.v.toISOString().slice(0,10),'2026-11-30');
  assert.equal(s.P3.t,'s');assert.equal(s.P3.v,'');
  const leap=fixture();leap.deliveries.rows[0][14]='2028-02-29';
  assert.equal((await unpack(leap)).book.Sheets.交付情况.O2.w,'2028-02-29');
});

test('汇总采购日期和入库日期为真实日期，空白保留且非法日期不能导出',async()=>{
  const data=fixture(),{book,bytes}=await unpack(data);
  assert.equal(book.Sheets.采购订单汇总.G1.v,'采购日期');
  for(const [name,address,expected] of [['采购订单汇总','G2','2026-10-31'],['采购入库汇总','H2','2026-11-30']]){
    const cell=book.Sheets[name][address];assert.equal(cell.t,'n');assert.equal(cell.z,'yyyy-mm-dd');assert.equal(cell.w,expected);
    const parsed=X.read(bytes,{type:'array',cellDates:true}).Sheets[name][address];assert.equal(parsed.t,'d');assert.equal(parsed.v.toISOString().slice(0,10),expected);
  }
  assert.equal(book.Sheets.采购订单汇总.G3.v,'');assert.equal(book.Sheets.采购订单汇总.G3.t,'s');
  data.receipts.rows[0][7]='';assert.equal((await unpack(data)).book.Sheets.采购入库汇总.H2.v,'');
  for(const [kind,column,location] of [['orders',6,'采购订单汇总!G2'],['receipts',7,'采购入库汇总!H2']]){
    const invalid=fixture();invalid[kind].rows[0][column]='2026-02-30';await assert.rejects(Export(invalid),new RegExp(location+' 日期异常'));
  }
});

test('三表使用蓝表头、白正文、深灰边框、冻结首行和无条件普通筛选',async()=>{
  const {book,zip}=await unpack(fixture()),styles=await zip.file('xl/styles.xml').async('string');
  const xfs=styles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
  assert.equal((styles.match(/<sz val="11"\/>/g)||[]).length,2);
  for(const style of ['thin','hair'])for(const side of ['left','right','top','bottom'])assert.match(styles,new RegExp(`<${side} style="${style}"><color rgb="FF404040"/>`));
  for(let i=0;i<3;i++){
    const s=book.Sheets[definitions[i][1]],xml=await zip.file(`xl/worksheets/sheet${i+1}.xml`).async('string');
    assert.match(xml,/<pane ySplit="1" topLeftCell="A2"[^>]*state="frozen"/);
    assert.doesNotMatch(xml,/<filterColumn|hidden="|<tableParts|<f[\s>]/);
    for(const cell of xml.match(/<c\b[^>]+>/g)){
      const header=cell.match(/\br="[A-Z]+(\d+)"/)[1]==='1',xf=xfs[Number(cell.match(/\bs="(\d+)"/)[1])];
      assert.match(xf,new RegExp(`borderId="${header?1:2}"`));assert.match(xf,new RegExp(`fillId="${header?3:2}"`));
      assert.match(xf,/horizontal="center" vertical="center"/);if(header)assert.match(xf,/wrapText="0"/);
    }
    assert.equal(s.A1.s.fgColor.rgb,'315B9D');assert.equal(s.A2.s.fgColor.rgb,'FFFFFF');
    assert.equal(s['!cols'].length,definitions[i][2]);assert(s['!cols'].every(c=>c.wch>=12));
  }
});

test('空结果仍生成三张表头及筛选，不扩大到空白行列',async()=>{
  const {book,zip}=await unpack({orders:{rows:[]},receipts:{rows:[]},deliveries:{rows:[]},errors:[]});
  for(let i=0;i<3;i++){
    const [,name,count]=definitions[i],s=book.Sheets[name],xml=await zip.file(`xl/worksheets/sheet${i+1}.xml`).async('string');
    assert.equal(s['!ref'],`A1:${X.utils.encode_col(count-1)}1`);assert.equal(s['!autofilter'].ref,s['!ref']);
    assert.equal(s.A2,undefined);assert.equal((xml.match(/<c\b/g)||[]).length,count);assert.match(xml,/state="frozen"/);
  }
});

test('创建人首列保留姓名与空白，列宽随姓名展开且筛选覆盖新增列',async()=>{
  const data=fixture(),name='创建人姓名用于验证完整显示';
  for(const [key] of definitions)data[key].rows[0][0]=name;
  const {book}=await unpack(data);
  for(const [key,sheetName,count] of definitions){
    const s=book.Sheets[sheetName];
    assert.equal(s.A1.v,'创建人');assert.equal(s.A2.v,name);assert.equal(s.A2.t,'s');assert.equal(s.A2.z,'@');
    assert(s['!cols'][0].wch>=name.length*2);
    assert.equal(s['!autofilter'].ref,`A1:${X.utils.encode_col(count-1)}${data[key].rows.length+1}`);
  }
  assert.equal(book.Sheets.采购订单汇总.A3.v,'');assert.equal(book.Sheets.交付情况.A3.v,'');
});

test('采购组织位于供应商前，以文本保留名称和空白且不挤占日期及数量',async()=>{
  const data=fixture(),{book}=await unpack(data);
  for(const [key,sheetName] of definitions){
    const s=book.Sheets[sheetName];
    assert.deepEqual(X.utils.sheet_to_json(s,{header:1})[0].slice(0,5),['创建人','事业部','运营','采购组织','供应商']);
    assert.equal(s.D2.v,'采购组织甲');assert.equal(s.D2.t,'s');assert.equal(s.D2.z,'@');
    assert.equal(s.E2.v,'供应商甲');assert.equal(s.A2.v,'李奇');
    data[key].rows[0][3]='';
  }
  const empty=(await unpack(data)).book;
  for(const [,sheetName] of definitions){assert.equal(empty.Sheets[sheetName].D2.v,'');assert.equal(empty.Sheets[sheetName].D2.t,'s');}
  assert.equal(book.Sheets.采购订单汇总.D3.v,'');assert.equal(book.Sheets.交付情况.D3.v,'');
});

test('列宽随内容调整，过长核对说明换行并增加行高，保留完整文字',async()=>{
  const data=fixture(),long='需要核实来源订单与交期。'.repeat(40);
  data.deliveries.rows[0][19]=long;data.deliveries.rows[1][19]='第一项\n第二项';
  const {book,zip}=await unpack(data),s=book.Sheets.交付情况,xml=await zip.file('xl/worksheets/sheet3.xml').async('string');
  assert.equal(s.T2.v,long);assert.equal(s.T3.v,'第一项\n第二项');assert(s['!cols'][19].wch>=240);assert(s['!cols'][19].width<=255);
  assert(s['!cols'][5].wch>12);assert(s['!cols'][15].wch>=16);
  for(const row of [2,3]){
    assert.match(xml,new RegExp(`<c\\b[^>]*r="T${row}"[^>]*s="4"`));
    assert(Number(xml.match(new RegExp(`<row\\b[^>]*r="${row}"[^>]*\\bht="([^"]+)"`))[1])>26);
  }
});

test('错误结果、非法数量、非法日期和错误列数拒绝导出',async()=>{
  await assert.rejects(Export({errors:['公式缓存缺失']}),/不能导出/);
  for(const value of [NaN,Infinity,'12',{},true]){
    const data=fixture();data.orders.rows[0][10]=value;await assert.rejects(Export(data),/采购订单汇总!K2 数量异常/);
  }
  for(const value of ['2026-02-29','2026-13-01','2026-11-31','2026/11/01',12345]){
    const data=fixture();data.deliveries.rows[0][14]=value;await assert.rejects(Export(data),/交付情况!O2 日期异常/);
  }
  const data=fixture();data.receipts.rows[0].push('额外列');await assert.rejects(Export(data),/必须为 15 列/);
  const invalid=fixture();invalid.deliveries.rows[0][19]={f:'1+1'};await assert.rejects(Export(invalid),/文本字段异常/);
});

test('多个采购日期与约定交期完整分行导出并自适应高度，单日期仍为日期且筛选20列',async()=>{
 const data=fixture();data.deliveries.rows[0][13]='2026-10-31\n2026-11-01';data.deliveries.rows[0][15]='2026-11-15\n2026-11-20\n2026-11-28';data.deliveries.rows[0][17]='';data.deliveries.rows[0][18]='待核对';
 const {book,zip}=await unpack(data),s=book.Sheets.交付情况,xml=await zip.file('xl/worksheets/sheet3.xml').async('string');
 assert.equal(s.N1.v,'采购日期');assert.equal(s.O1.v,'入库日期');assert.equal(s.P1.v,'约定交货日期');
 assert.equal(s.N2.v,data.deliveries.rows[0][13]);assert.equal(s.N2.t,'s');assert.equal(s.P2.v,data.deliveries.rows[0][15]);assert.equal(s.P2.t,'s');
 assert.equal(s.O2.t,'n');assert.equal(s.O2.z,'yyyy-mm-dd');assert.equal(s.Q2.v,1234.56789);assert.equal(s.Q2.z,'0');assert.equal(s.R2.v,'');assert.equal(s.S2.v,'待核对');
 assert.equal(s['!autofilter'].ref,'A1:T3');assert.match(xml,/<c\b[^>]*r="P2"[^>]*s="4"/);assert(Number(xml.match(/<row\b[^>]*r="2"[^>]*\bht="([^"]+)"/)[1])>=53);
 for(const index of [13,15])for(const value of ['2026-11-01\n2026-02-30','2026-11-01\n','2026-11-01\n未知']){
  const invalid=fixture();invalid.deliveries.rows[0][index]=value;await assert.rejects(Export(invalid),/日期异常/);
 }
});
