const test = require('node:test');
const assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js');
const Zip = require('../vendor/jszip.min.js');
const Export = require('../quarter-budget-export.js');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const record = (changes = {}) => ({id:'r1',month:46327,monthKey:'2026-11',paymentTime:'2026-11-01',supplier:'供应商甲',subject:'迈德斯特',oa:'000123',summary:'货款',amount:100,cents:10000,status:'未支付',notes:'',category:'未预估付款',owner:'李奇',excluded:'否',related:false,...changes});
const result = (records = [record()], changes = {}) => ({records,summary:{classified:[{monthKey:'2026-11',category:'未预估付款',totalCents:10000,paidCents:0,remainingCents:10000}],monthly:[{monthKey:'2026-11',totalCents:10000,paidCents:0,remainingCents:10000}],totals:{totalCents:10000,paidCents:0,remainingCents:10000},...changes}});
async function read(data,options) {
  const bytes = await Export(data,options);
  assert(bytes instanceof Uint8Array);
  const book = X.read(bytes,{type:'array',cellNF:true,cellStyles:true});
  const zip = await Zip.loadAsync(bytes);
  return {bytes,book,zip};
}
test('1904日期系统合并导出为年月文本，内部月份保持原数值', async () => {
  const Core = require('../quarter-budget-core.js');
  const source = {filename:'1904.xlsx',fingerprint:'1904',book:{SheetNames:['付款汇总明细'],Workbook:{WBProps:{date1904:true}},Sheets:{付款汇总明细:X.utils.aoa_to_sheet([Core.HEADERS,[44865,'合成供应商','主体','FP001','货款',100,'未支付','原备注','人工分类','跟单员','否']])}}};
  const empty = role => ({filename:role+'.xlsx',fingerprint:role,book:{SheetNames:['明细'],Sheets:{明细:X.utils.aoa_to_sheet([Core.HEADERS])}}});
  const built = Core.build({negotiated:empty('negotiated'),ledger:empty('ledger'),budget:source},{budgetStartMonth:'2026-11'});
  assert.equal(built.records[0].month,44865);
  const {book} = await read(built);
  assert.equal(book.Sheets.付款汇总明细.A2.v,'2026年11月');
  assert.equal(book.Sheets.付款汇总明细.A2.t,'s');
  assert.equal(book.Sheets.付款汇总明细.A2.z,'@');
  assert.equal(book.Sheets.付款汇总明细.A2.w,'2026年11月');
  assert.match(book.Sheets.付款汇总明细.I2.v,/原备注/);assert.match(book.Sheets.付款汇总明细.I2.v,/1904.xlsx/);
  assert.equal(source.book.Sheets.付款汇总明细.A2.v,44865);
});
const xml = (zip, index) => zip.file(`xl/worksheets/sheet${index}.xml`).async('string');
function stylesFrom(text) {
  return {
    xfs:text.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*(?:\/>|>[\s\S]*?<\/xf>)/g),
    fills:text.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/)[1].match(/<fill>[\s\S]*?<\/fill>/g),
    borders:text.match(/<borders\b[^>]*>([\s\S]*?)<\/borders>/)[1].match(/<border>[\s\S]*?<\/border>/g)
  };
}
function styleAt(sheetXml, styles, address) {
  const attrs = sheetXml.match(new RegExp(`<c\\b(?=[^>]*\\br="${address}")[^>]*>`))[0];
  const xf = styles.xfs[Number(attrs.match(/\bs="(\d+)"/)?.[1] || 0)];
  const fill = styles.fills[Number(xf.match(/\bfillId="(\d+)"/)[1])];
  return {xf,color:fill.match(/\brgb="([^"]+)"/)?.[1],border:styles.borders[Number(xf.match(/\bborderId="(\d+)"/)[1])]};
}

test('固定13列，两张表；月份为文本、付款时间为原生日期，金额精度、空值和文本不变且没有公式', async () => {
  const data = result([
    record({amount:123.456,cents:12346,summary:'=1+1',notes:'=HYPERLINK("https://example.invalid","text")'}),
    record({id:'r2',month:'月份待定',monthKey:'',amount:0,cents:0,oa:'=SUM(1,2)'}),
    record({id:'r3',paymentTime:'',month:null,monthKey:'',amount:null,cents:null,summary:'',excluded:'是',notes:'缺少金额，人工确认剔除'}),
    record({id:'r4',paymentTime:'2027年11月/12月',month:'2027年11月/12月',monthKey:'',amount:'待核对',cents:null,excluded:'是',notes:'异常金额，人工确认剔除'})
  ]);
  const before = JSON.stringify(data), {book} = await read(data), sheet = book.Sheets.付款汇总明细;
  assert.deepEqual(book.SheetNames,['付款汇总明细','付款预算汇总']);
  assert.deepEqual(X.utils.sheet_to_json(sheet,{header:1})[0],['预估付款月份','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','付款时间','是否已支付','备注与处理依据','分类','跟单员','是否剔除','备注']);
  assert.equal(sheet.A2.t,'s'); assert.equal(sheet.A2.v,'2026年11月'); assert.equal(sheet.A2.z,'@'); assert.equal(sheet.A2.w,'2026年11月');
  assert.equal(sheet.F2.v,123.456); assert.equal(sheet.F2.z,'0.00'); assert.equal(sheet.F2.w,'123.46');
  assert.equal(sheet.F3.v,0); assert.equal(sheet.F3.t,'n'); assert.equal(sheet.F4.v,''); assert.equal(sheet.F4.t,'s');
  assert.equal(sheet.A3.v,'月份待定'); assert.equal(sheet.A4.v,''); assert.equal(sheet.A5.v,'2027年11月/12月'); assert.equal(sheet.F5.v,'待核对');
  assert.equal(sheet.D2.v,'000123'); assert.equal(sheet.D2.t,'s'); assert.equal(sheet.D3.v,'=SUM(1,2)');
  assert.equal(sheet.E2.v,'=1+1'); assert.equal(sheet.I2.v,'=HYPERLINK("https://example.invalid","text")');
  for (const name of book.SheetNames) for (const [address,value] of Object.entries(book.Sheets[name])) if(!address.startsWith('!')) assert.equal(value.f,undefined);
  assert.equal(JSON.stringify(data),before);
});

test('同页按月分类和按月汇总，记录数不同也正确，剔除记录仍保留明细但不重算core汇总', async () => {
  const totals={totalCents:12345,paidCents:2345,remainingCents:10000};
  const data=result([record(),record({id:'excluded',amount:999,excluded:'是',related:true})],{
    classified:[{monthKey:'2026-11',category:'正常付款',totalCents:2345,paidCents:2345,remainingCents:0},{monthKey:'2026-11',category:'未预估付款',totalCents:5000,paidCents:0,remainingCents:5000},{monthKey:'',category:'未预估付款',totalCents:5000,paidCents:0,remainingCents:5000}],
    monthly:[{monthKey:'2026-11',totalCents:7345,paidCents:2345,remainingCents:5000},{monthKey:'',totalCents:5000,paidCents:0,remainingCents:5000}],totals
  });
  const {book}=await read(data),s=book.Sheets.付款预算汇总;
  assert.deepEqual(X.utils.sheet_to_json(s,{header:1})[0],['付款月份','分类','申请总金额','已付款金额','剩余付款金额','备注']);
  assert.deepEqual(X.utils.sheet_to_json(s,{header:1})[6],['付款月份','申请总金额','已付款金额','剩余付款金额','备注']);
  assert.equal(s.A2.v,'2026年11月'); assert.equal(s.A2.t,'s'); assert.equal(s.A2.z,'@'); assert.equal(s.A4.v,'月份待核对'); assert.equal(s.A9.v,'月份待核对');
  assert.deepEqual([s.C5.v,s.D5.v,s.E5.v],[123.45,23.45,100]);
  assert.deepEqual([s.B10.v,s.C10.v,s.D10.v],[123.45,23.45,100]);
  assert.equal(s.F5.v,''); assert.equal(s.E10.v,'');
  assert.equal(book.Sheets.付款汇总明细.F3.v,999); assert.equal(book.Sheets.付款汇总明细.L3.v,'是');
});

test('related无论是否剔除都整行浅红，其余已支付仅金额和状态浅红，其他白底', async () => {
  const {zip}=await read(result([
    record({related:true,excluded:'是'}),record({related:true,excluded:'否'}),record({status:'已支付'}),record()
  ]));
  const styles=stylesFrom(await zip.file('xl/styles.xml').async('string')),sheet=await xml(zip,1);
  for(const row of[2,3])for(let col=0;col<13;col++)assert.equal(styleAt(sheet,styles,X.utils.encode_col(col)+row).color,'FFFFC7CE');
  for(let col=0;col<13;col++)assert.equal(styleAt(sheet,styles,X.utils.encode_col(col)+'4').color,[5,7].includes(col)?'FFFFC7CE':'FFFFFFFF');
  for(let col=0;col<13;col++)assert.equal(styleAt(sheet,styles,X.utils.encode_col(col)+'5').color,'FFFFFFFF');
});

test('普通明细筛选可取消，全部可见，两页冻结表头、居中换行边框，无Excel Table', async () => {
  const {zip,book}=await read(result([record(),record({id:'other'})]));
  assert.equal(book.Sheets.付款汇总明细['!autofilter'].ref,'A1:M3');
  assert(!Object.keys(zip.files).some(name=>name.startsWith('xl/tables/')));
  const styles=stylesFrom(await zip.file('xl/styles.xml').async('string'));
  for(const index of[1,2]){
    const sheet=await xml(zip,index);
    assert.match(sheet,/<pane[^>]*ySplit="1"[^>]*topLeftCell="A2"[^>]*state="frozen"/);
    assert.doesNotMatch(sheet,/hidden="1"|<filterColumn\b|<tableParts\b/);
    const style=styleAt(sheet,styles,'A2').xf;
    assert.match(style,/horizontal="center" vertical="center" wrapText="1" shrinkToFit="0"/);
    assert.match(style,/borderId="1"/);
    for(const c of sheet.match(/<c\b[^>]+>/g)){
      const address=c.match(/\br="([A-Z]+\d+)"/)[1];
      const border=styleAt(sheet,styles,address).border;
      for(const side of ['left','right','top','bottom'])assert.match(border,new RegExp(`<${side} style="thin"><color rgb="FF404040"/></${side}>`),address);
    }
  }
  assert.match(await xml(zip,1),/<autoFilter ref="A1:M3"\/>/);
  assert.doesNotMatch(await xml(zip,2),/<autoFilter\b/);
});

test('有内容行的空白备注保留边框，汇总分隔行不画，零及false有效；空日期不能作为空白行绕过校验',async()=>{
  await assert.rejects(Export(result([record({paymentTime:'',month:null,monthKey:'',amount:0,cents:0})])),/付款日期/);
  const {zip,book}=await read(result([record({supplier:false,notes:' \n ',summary:null,amount:0,cents:0,related:true}),record({amount:0,cents:0}),record({supplier:false})],{classified:[],monthly:[],totals:{totalCents:0,paidCents:0,remainingCents:0}}));
  const styles=stylesFrom(await zip.file('xl/styles.xml').async('string')),detail=await xml(zip,1),summary=await xml(zip,2);
  for(const address of ['E2','I2','B2','F2']){assert.match(styleAt(detail,styles,address).border,/style="thin"/);assert.equal(styleAt(detail,styles,address).color,'FFFFC7CE');}
  for(const address of ['A3','F3','I3','A4','B4','I4'])assert.match(styleAt(detail,styles,address).border,/style="thin"/);
  assert.equal(book.Sheets.付款汇总明细.B2.v,'false');assert.equal(book.Sheets.付款汇总明细.F2.v,0);assert.equal(book.Sheets.付款汇总明细.F2.z,'0.00');assert.equal(book.Sheets.付款汇总明细.I2.v,' \n ');
  assert.match(styleAt(summary,styles,'B2').border,/style="thin"/);assert.match(styleAt(summary,styles,'C2').border,/style="thin"/);assert.match(styleAt(summary,styles,'B2').xf,/fontId="2"/);
  assert.doesNotMatch(summary,/<c\b[^>]*\br="[A-Z]+3"/);assert.equal(book.Sheets.付款汇总明细['!ref'],'A1:M4');assert.equal(book.Sheets.付款汇总明细.N2,undefined);
});

test('多行备注按内容增加行高，不裁切内容，超过Excel行高上限明确报错', async () => {
  const note='分批付款：保留对应OA与原金额。\n'.repeat(12)+'尾行';
  const {zip,book}=await read(result([record({notes:note})]));
  const row=(await xml(zip,1)).match(/<row\b(?=[^>]*\br="2")[^>]*>/)[0];
  const height=Number(row.match(/\bht="([^"]+)"/)[1]);
  assert(height>=13*16+10&&height<=409); assert.equal(book.Sheets.付款汇总明细.I2.v,note);
  await assert.rejects(Export(result([record({notes:'说明\n'.repeat(30)})])),/付款汇总明细第2行.*内容过长/);
});

test('空结果仍输出两张表、零合计、合法筛选和动态汇总行', async () => {
  const {book}=await read(result([],{classified:[],monthly:[],totals:{totalCents:0,paidCents:0,remainingCents:0}}));
  assert.equal(book.Sheets.付款汇总明细['!ref'],'A1:M1');
  assert.equal(book.Sheets.付款汇总明细['!autofilter'].ref,'A1:M1');
  const s=book.Sheets.付款预算汇总;
  assert.deepEqual([s.C2.v,s.D2.v,s.E2.v,s.B5.v,s.C5.v,s.D5.v],[0,0,0,0,0,0]);
  assert.equal(s.F2.v,''); assert.equal(s.E5.v,'');
});

test('异常数字和缺失输入阻止导出，不把未知金额写成零', async () => {
  await assert.rejects(Export({}),/缺少季度预算整理结果/);
  await assert.rejects(Export(result([record({amount:Infinity})])),/无效数字/);
  await assert.rejects(Export(result([],{totals:{totalCents:NaN,paidCents:0,remainingCents:0}})),/汇总金额无效/);
});

test('下载端再次拦截未完成核对及空金额，已确认剔除仍保留原空值',async()=>{
  await assert.rejects(Export({...result(),canExport:false}),/未完成.*核对/);
  await assert.rejects(Export({...result(),issues:[{blocking:true,resolved:false}]}),/未完成.*核对/);
  await assert.rejects(Export(result([record({amount:null,cents:null})])),/空白金额/);
  const {book}=await read(result([record({amount:null,cents:null,excluded:'是',notes:'缺少金额，已确认本次剔除'})],{classified:[],monthly:[],totals:{totalCents:0,paidCents:0,remainingCents:0}}));
  assert.equal(book.Sheets.付款汇总明细.F2.v,'');assert.equal(book.Sheets.付款汇总明细.L2.v,'是');
});

test('按月明细保留空白、月份和异常日期并标记待补填，完整下载仍校验准确日期',async()=>{
 for(const paymentTime of ['',null,'2026年12月','2026-12','待核对','2026-02-30','2026-02-29']){
  const data={...result([record({paymentTime})]),canExport:true,issues:[]};
  await assert.rejects(Export(data),/补填预计付款日期/);
  const pending=(await readMonths(data,['2026-11'])).book.Sheets['2026年11月'];
  assert.equal(pending.I2.v,paymentTime??'');assert.match(pending.Q2.v,/预计付款日期待补填/);
  const excluded={...result([record({paymentTime,excluded:'是'})],{classified:[],monthly:[],totals:{totalCents:0,paidCents:0,remainingCents:0}}),canExport:true};
  const full=(await read(excluded)).book.Sheets.付款汇总明细,monthly=(await readMonths(excluded,['2026-11'])).book.Sheets['2026年11月'];assert.equal(full.G2.v,paymentTime??'');assert.equal(monthly.I2.v,paymentTime??'');
 }
 const accurate={...result([record({paymentTime:'2028-02-29'})]),canExport:true},full=(await read(accurate)).book.Sheets.付款汇总明细;assert.equal(full.G2.t,'n');assert.equal(full.G2.w,'2028年02月29日');
});

test('预计付款日期决策更新或清空后拒绝过期下载，源准确日期不被无关旧决策覆盖',async()=>{
 const data={...result([record({paymentTime:'2026-11-25',requiresEstimatedPaymentDate:true,originalPaymentTime:'2026年11月'})]),canExport:true};
 for(const estimatedPaymentDate of ['2026-11-26','','错误日期',null]){
  const decisions={r1:{estimatedPaymentDate}};await assert.rejects(Export(data,{decisions}),/预计付款日期已变化/);await assert.rejects(Export.byMonth(data,{months:['2026-11'],decisions}),/预计付款日期已变化/);
 }
 const decisions={r1:{estimatedPaymentDate:'2026-11-25'}},full=(await read(data,{decisions})).book.Sheets.付款汇总明细;assert.equal(full.G2.w,'2026年11月25日');
 const original={...result([record({paymentTime:'2026-11-01',requiresEstimatedPaymentDate:false})]),canExport:true},ignored={r1:{estimatedPaymentDate:'2027-01-01'}};assert.equal((await read(original,{decisions:ignored})).book.Sheets.付款汇总明细.G2.w,'2026年11月01日');assert.equal((await readMonths(original,['2026-11'],ignored)).book.Sheets['2026年11月'].I2.w,'2026年11月01日');
});

test('已校验的文本金额导出为数值，原记录内容不被改写',async()=>{
  const data=result([record({amount:'￥1,378.00',cents:137800})],{classified:[],monthly:[],totals:{totalCents:137800,paidCents:0,remainingCents:137800}});
  const {book}=await read(data);assert.equal(book.Sheets.付款汇总明细.F2.t,'n');assert.equal(book.Sheets.付款汇总明细.F2.v,1378);assert.equal(data.records[0].amount,'￥1,378.00');
});

test('手工预算对比独立第三表，合计差额与来源准确，格式范围不含多余空白',async()=>{
  const data=result();
  data.comparison={monthKey:'2026-11',rows:[
    {monthKey:'2026-11',supplier:'供应商甲',subject:'迈德斯特',category:'正常付款-预估付款',systemCents:1489200,manualCents:1489200,differenceCents:0,status:'一致',systemSources:[{file:'预估.xlsx',sheet:'邢芳芳',row:3}],manualSources:[{file:'手工.xlsx',sheet:'Sheet1',row:52}]},
    {monthKey:'2026-11',supplier:'供应商乙',subject:'国源',category:'正常付款-正常对账表',systemCents:100,manualCents:300,differenceCents:-200,status:'金额差异',systemSources:[{file:'台账.xlsx',sheet:'对账明细-李奇',row:2},{file:'台账.xlsx',sheet:'对账明细-李奇',row:3}],manualSources:[{file:'手工.xlsx',sheet:'Sheet1',row:10}]},
    {monthKey:'2026-11',supplier:'=1+1',subject:'国源',category:'正常付款-预估付款',systemCents:50,manualCents:0,differenceCents:50,status:'仅系统有',systemSources:[],manualSources:[]}
  ],totals:{systemCents:1489350,manualCents:1489500,differenceCents:-150}};
  const before=JSON.stringify(data),{book,zip}=await read(data),s=book.Sheets.下月预算对比;
  assert.deepEqual(book.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比']);
  assert.deepEqual([s.E5.v,s.F5.v,s.G5.v],[14893.5,14895,-1.5]);
  assert.deepEqual([s.E3.v,s.F3.v,s.G3.v],[1,3,-2]);assert.equal(s.G2.v,0);assert.equal(s.G2.t,'n');assert.equal(s.G2.z,'0.00');
  assert.equal(s.A2.v,'2026年11月');assert.equal(s.B4.v,'=1+1');assert.equal(s.B4.f,undefined);
  assert.equal(s.I3.v,'台账.xlsx / 对账明细-李奇 / 第2、3行');assert.equal(s.J2.v,'手工.xlsx / Sheet1 / 第52行');
  assert.equal(s['!ref'],'A1:J5');assert.equal(s['!autofilter'].ref,'A1:J4');assert.equal(s.K1,undefined);
  const content=await xml(zip,3),styles=stylesFrom(await zip.file('xl/styles.xml').async('string'));
  assert.match(content,/topLeftCell="A2"/);assert.doesNotMatch(content,/<filterColumn|hidden="1"/);
  assert.equal(styleAt(content,styles,'G2').color,'FFFFFFFF');assert.equal(styleAt(content,styles,'G3').color,'FFFFC7CE');
  for(const [address,value]of Object.entries(s))if(!address.startsWith('!'))assert.equal(value.f,undefined);
  assert.equal(JSON.stringify(data),before);
});

test('手工对比为空也提供表头和零合计，未知金额不能被导出为零',async()=>{
  const data=result();data.comparison={monthKey:'2026-12',rows:[],totals:{systemCents:0,manualCents:0,differenceCents:0}};
  const {book}=await read(data),s=book.Sheets.下月预算对比;assert.equal(s['!ref'],'A1:J2');assert.equal(s['!autofilter'],undefined);assert.equal(s.G2.v,0);
  data.comparison.totals.manualCents=null;await assert.rejects(Export(data),/汇总金额无效/);
});

test('同供应商不同金额逐笔导出，同额歧义各自保留，来源与合计不重复',async()=>{
  const Core=require('../quarter-budget-core.js'),supplier='逐笔验收供应商',category='正常付款-正常对账表';
  const serial=(Date.parse('2026-12-01T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
  const payment=(amount,summary,oa)=>[serial,supplier,'国源',oa,summary,amount,'未支付','原始备注',category,'操思敏','否'];
  const source=(role,rows)=>{
    const name={negotiated:'谈判付款付款表付款节奏',ledger:'正常付款',budget:'预估预算',manualBudget:'Sheet1'}[role];
    return {filename:role+'.xlsx',fingerprint:role,book:{SheetNames:[name],Sheets:{[name]:X.utils.aoa_to_sheet([Core.HEADERS,...rows])}}};
  };
  const ordinary=payment(221760,'货款','OA001'),accessories=payment(14820,'配件款','OA002');
  const repeated=payment(100,'相同分期','OA003'),zero=payment(0,'零金额','ZERO001');
  const input={negotiated:source('negotiated',[]),budget:source('budget',[]),
    ledger:source('ledger',[ordinary,accessories,repeated,repeated,zero,payment(7,'仅系统货款','SYS007')]),
    manualBudget:source('manualBudget',[accessories,ordinary,repeated,repeated,zero,payment(9,'仅手工货款','MAN009')])
  };
  const initial=Core.build(input,{budgetStartMonth:'2026-12'});assert.equal(initial.canExport,false);await assert.rejects(Export(initial),/未完成.*核对/);
  const {data}=confirmedExport(input);
  assert.equal(data.canExport,true);assert.equal(data.comparison.rows.length,9);
  assert(data.comparison.rows.every(row=>row.systemSources.length<=1&&row.manualSources.length<=1));
  const before=JSON.stringify(data),{book,zip}=await read(data),sheet=book.Sheets.下月预算对比;
  const rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}),body=rows.slice(1,-1),total=rows.at(-1);
  assert.deepEqual(rows[0],['付款月份','供应商名称','付款主体','分类','系统预算金额','手工预算金额','差异金额','核对结果','系统来源','手工来源']);
  assert.equal(body.length,9);assert(body.every(row=>row.length===10&&row[0]==='2026年12月'&&row[1]===supplier&&row[2]==='国源'&&row[3]===category));
  const pairs=body.map(row=>JSON.stringify(row.slice(4,6))).sort();
  assert.deepEqual(pairs,[[221760,221760],[14820,14820],[0,0],[100,0],[100,0],[0,100],[0,100],[7,0],[0,9]].map(JSON.stringify).sort());
  assert.equal(body.find(row=>row[4]===221760)[8],'ledger.xlsx / 正常付款 / 第2行');
  assert.equal(body.find(row=>row[4]===221760)[9],'manualBudget.xlsx / Sheet1 / 第3行');
  assert.equal(body.find(row=>row[4]===14820)[8],'ledger.xlsx / 正常付款 / 第3行');
  assert.equal(body.find(row=>row[4]===14820)[9],'manualBudget.xlsx / Sheet1 / 第2行');
  for(const [column,file,sheetName] of [[8,'ledger.xlsx','正常付款'],[9,'manualBudget.xlsx','Sheet1']]){
    assert.deepEqual(body.map(row=>row[column]).filter(Boolean).sort(),[2,3,4,5,6,7].map(row=>file+' / '+sheetName+' / 第'+row+'行').sort());
  }
  assert.equal(rows.filter(row=>row[1]==='合计').length,1);assert.deepEqual(total.slice(4,7),[236787,236789,-2]);
  for(const column of [4,5,6])assert.equal(body.reduce((sum,row)=>sum+row[column],0),total[column]);
  assert.equal(sheet['!ref'],'A1:J11');assert.equal(sheet['!autofilter'].ref,'A1:J10');assert.equal(sheet.K1,undefined);
  assert.doesNotMatch(await xml(zip,3),/<mergeCells\b|<filterColumn\b|hidden="1"/);
  for(const [address,value] of Object.entries(sheet))if(!address.startsWith('!'))assert.equal(value.f,undefined);
  assert.equal(JSON.stringify(data),before);
});

test('仅手工记录保留或剔除后导出审计明细，手工基准和来源始终保留',async()=>{
  const Core=require('../quarter-budget-core.js'),serial=(Date.parse('2026-12-18T00:00:00Z')-Date.UTC(1899,11,30))/86400000;
  const source=(role,rows=[])=>{
    const name={negotiated:'谈判付款付款表付款节奏',ledger:'正常付款',budget:'预估预算',manualBudget:'Sheet1'}[role];
    return {filename:role+'.xlsx',fingerprint:role,book:{SheetNames:[name],Sheets:{[name]:X.utils.aoa_to_sheet([Core.HEADERS,...rows])}}};
  };
  const input={negotiated:source('negotiated'),ledger:source('ledger'),budget:source('budget'),manualBudget:source('manualBudget',[
    [serial,'仅手工供应商','国源','MANUAL001','手工货款',123.45,'已支付','手工原备注','正常付款-正常对账表','操思敏','否']
  ])};
  const build=decisions=>Core.build(input,{budgetStartMonth:'2026-12',decisions}),initial=build({}),id=initial.manualRecords[0].id,original=JSON.stringify(input);
  for(const excluded of ['否','是']){
    const reason=excluded==='否'?'核对后补入本月预算':'本月明确不计入',data=build({[id]:{excluded,reason}}),before=JSON.stringify(data);
    const {book}=await read(data),detail=book.Sheets.付款汇总明细,comparison=book.Sheets.下月预算对比,system=excluded==='否'?123.45:0;
    assert.equal(detail['!ref'],'A1:M2');assert.equal(detail.F2.v,123.45);assert.equal(detail.H2.v,'待核对');assert.equal(detail.L2.v,excluded);
    assert.match(detail.I2.v,/手工原备注/);assert(detail.I2.v.includes(reason));assert.match(detail.I2.v,/manualBudget.xlsx.*Sheet1.*第2行/);
    assert.equal(comparison['!ref'],'A1:J3');assert.equal(comparison['!autofilter'].ref,'A1:J2');
    assert.deepEqual([comparison.E2.v,comparison.F2.v,comparison.G2.v],[system,123.45,system-123.45]);
    assert.deepEqual([comparison.E3.v,comparison.F3.v,comparison.G3.v],[system,123.45,system-123.45]);
    assert.equal(comparison.H2.v,excluded==='否'?'一致':'仅手工有');
    assert.equal(comparison.I2.v,excluded==='否'?'manualBudget.xlsx / Sheet1 / 第2行':'');assert.equal(comparison.J2.v,'manualBudget.xlsx / Sheet1 / 第2行');
    assert.equal(book.Sheets.付款预算汇总.C2.v,system);assert.equal(data.summary.totals.paidCents,0,'手工已支付字样不能充当付款依据');
    assert.equal(JSON.stringify(data),before);
  }
  for(const decisions of [{}, {[id]:{excluded:'',reason:'只记录说明，尚未决定'}}]){
    const data=build(decisions);assert.equal(data.canExport,false);await assert.rejects(Export(data),/未完成.*核对/);assert.equal(data.comparison.totals.manualCents,12345);
  }
  assert.equal(JSON.stringify(input),original);
});

test('月份只作展示，不参与数值求和；缺年份数值保留文本，零金额仍为数值', async () => {
  const data=result([record({amount:0,cents:0}),record({month:11,monthKey:'',amount:0,cents:0}),record({month:'2027-01-31',monthKey:'2027-01',amount:1,cents:100})]);
  const {book}=await read(data),sheet=book.Sheets.付款汇总明细;
  assert.deepEqual([sheet.A2.v,sheet.A3.v,sheet.A4.v],['2026年11月','11','2027年1月']);
  for(const address of ['A2','A3','A4']){assert.equal(sheet[address].t,'s');assert.equal(sheet[address].z,'@');assert.equal(sheet[address].f,undefined);}
  for(const address of ['F2','F3']){assert.equal(sheet[address].t,'n');assert.equal(sheet[address].v,0);}
  assert.equal([sheet.A2,sheet.A3,sheet.A4,sheet.F2,sheet.F3,sheet.F4].filter(c=>c.t==='n').reduce((sum,c)=>sum+c.v,0),1);
});

test('浏览器UMD入口可直接使用本地XLSX和JSZip导出', async () => {
  const context = {XLSX:X,JSZip:Zip,QuarterBudgetCore:Core};
  vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../quarter-budget-export.js'),'utf8'),context);
  assert.equal(typeof context.QuarterBudgetExport,'function');
  const bytes = await context.QuarterBudgetExport(result());
  const book = X.read(bytes,{type:'array'});
  assert.deepEqual(book.SheetNames,['付款汇总明细','付款预算汇总']);
  assert.equal(book.Sheets.付款汇总明细.B2.v,'供应商甲');
});

const Core=require('../quarter-budget-core.js');
const exportSource=(role,rows=[])=>{const name={negotiated:'谈判付款付款表付款节奏',ledger:'正常付款',budget:'预估预算',manualBudget:'Sheet1'}[role];return {filename:role+'.xlsx',fingerprint:role,book:{SheetNames:[name],Sheets:{[name]:X.utils.aoa_to_sheet([Core.HEADERS,...rows])}}};};
const exportRow=(changes={})=>{const r={month:'2026-12-18',supplier:'合成供应商',subject:'国源',oa:'',summary:'货款',amount:100,status:'未支付',notes:'原备注',category:'正常付款-正常对账表',owner:'操思敏',excluded:'否',...changes};return [r.month,r.supplier,r.subject,r.oa,r.summary,r.amount,r.status,r.notes,r.category,r.owner,r.excluded];};
const exportInputs=(ledger=[],budget=[],manual=[])=>({negotiated:exportSource('negotiated'),ledger:exportSource('ledger',ledger),budget:exportSource('budget',budget),manualBudget:exportSource('manualBudget',manual)});
const exportBuild=(inputs,decisions={})=>Core.build(inputs,{budgetStartMonth:'2026-12',decisions});
function confirmedExport(inputs,initial={}){
 const decisions=structuredClone(initial),pending=exportBuild(inputs,decisions);
 for(const row of pending.comparison.rows.filter(r=>!r.reviewed)){const id=row.systemRecordId||row.manualRecordId;decisions[id]={...decisions[id],excluded:row.systemRecordId?'否':'是',reason:decisions[id]?.reason||'逐笔确认预算差异'};}
 return {data:exportBuild(inputs,decisions),decisions};
}
async function readMonths(data,months,decisions={}){const bytes=await Export.byMonth(data,{months,decisions});assert(bytes instanceof Uint8Array);return {book:X.read(bytes,{type:'array',cellNF:true,cellStyles:true}),zip:await Zip.loadAsync(bytes)};}

test('手工补入并改到次月时，原月基准与次月系统付款分别下载，不错挂比较或重复计入',async()=>{
 const inputs=exportInputs([],[],[exportRow({month:'2026年12月',supplier:'跨月手工付款',amount:123.45,notes:'原手工基准备注'})]),before=JSON.stringify(inputs),initial=exportBuild(inputs),id=initial.manualRecords[0].id;
 const decisions={[id]:{excluded:'否',reason:'核对后纳入一月',estimatedPaymentDate:'2027-01-05'}},data=exportBuild(inputs,decisions);assert.equal(data.canExport,true);assert.equal(data.records.length,1);assert.equal(data.records[0].monthKey,'2027-01');assert.equal(data.manualRecords[0].monthKey,'2026-12');
 assert.deepEqual(Export.months(data,decisions).map(row=>[row.key,row.count]),[['2026-12',1],['2027-01',1]]);
 const {book}=await readMonths(data,['2026-12','2027-01'],decisions),dec=book.Sheets['2026年12月'],jan=book.Sheets['2027年1月'];
 assert.equal(dec['!ref'],'A1:R2');assert.equal(jan['!ref'],'A1:R2');assert.equal(dec.I2.v,'2026年12月');assert.equal(dec.I2.t,'s');assert.deepEqual([dec.J2.v,dec.K2.v,dec.L2.v],[0,123.45,-123.45]);assert.match(dec.Q2.v,/已确认保留至2027年1月/);assert.match(dec.Q2.v,/无需重复确认/);
 assert.equal(jan.I2.w,'2027年01月05日');assert.equal(jan.J2.v,123.45);assert.equal(jan.K2.v,'');assert.equal(jan.M2.v,'非对比月份');assert.equal(dec.J2.v+jan.J2.v,123.45);assert.match(dec.O2.v,/manualBudget.xlsx/);assert.match(jan.N2.v,/manualBudget.xlsx/);
 const full=(await read(data,{decisions})).book.Sheets.付款汇总明细;assert.equal(full['!ref'],'A1:M2');assert.equal(full.A2.v,'2027年1月');assert.equal(full.F2.v,123.45);assert.equal(full.G2.w,'2027年01月05日');assert.equal(full.M2.v,'核对后纳入一月');assert.equal(JSON.stringify(inputs),before);
});

test('备注列只写明确保留的实际理由，来源备注与处理依据保持原列且金额不变',async()=>{
 const names=['人工保留多行','人工保留无理由','自动一致','仅补充说明','人工剔除'];
 const rows=names.map((supplier,index)=>exportRow({supplier,oa:'REVIEW'+index,amount:index+1,notes:'原备注：'+supplier}));
 const inputs=exportInputs(rows,[],[...rows,exportRow({supplier:'人工补入',oa:'MANUAL',amount:7,notes:'手工原备注'})]);
 const initial=exportBuild(inputs),ids=Object.fromEntries(initial.records.map(r=>[r.supplier,r.id])),manualId=initial.manualRecords.find(r=>r.supplier==='人工补入').id;
 const reason='  11月27日收集新增\n人工确认保留原始文字\n=1+1  ',decisions={
  [ids.人工保留多行]:{excluded:'否',reason},[ids.人工保留无理由]:{excluded:'否',reason:''},
  [ids.仅补充说明]:{excluded:'',reason:'只添加核对说明'},[ids.人工剔除]:{excluded:'是',reason:'本期不纳入'},
  [manualId]:{excluded:'否',reason:'人工补入\n已确认来源'}
 };
 const data=exportBuild(inputs,decisions),before=JSON.stringify(data),saved=JSON.stringify(decisions),sourceBefore=JSON.stringify(inputs);assert.equal(data.canExport,true);
 const {book}=await read(data,{decisions}),detail=book.Sheets.付款汇总明细,fullRows=X.utils.sheet_to_json(detail,{header:1,defval:''});
 assert.equal(fullRows[0].length,13);assert.equal(fullRows[0][8],'备注与处理依据');assert.equal(fullRows[0][12],'备注');assert.equal(fullRows[0].filter(h=>h==='备注').length,1);assert(!fullRows[0].includes('人工确认备注'));assert.equal(detail['!autofilter'].ref,'A1:M'+fullRows.length);
 const expected={'人工保留多行':reason.trim(),'人工保留无理由':'','自动一致':'','仅补充说明':'','人工剔除':'','人工补入':'人工补入\n已确认来源'};
 for(const r of data.records){const row=fullRows.find(row=>row[1]===r.supplier);assert.equal(row[12],expected[r.supplier]);assert.equal(row[8],r.notes);assert.equal(row[5],r.amount);}
 const monthly=(await readMonths(data,['2026-12'],decisions)).book,sheet=monthly.Sheets['2026年12月'],monthlyRows=X.utils.sheet_to_json(sheet,{header:1,defval:''});
 assert.equal(monthlyRows[0].length,18);assert.equal(monthlyRows[0][15],'备注与处理依据');assert.equal(monthlyRows[0][17],'备注');assert.equal(monthlyRows[0].filter(h=>h==='备注').length,1);assert(!monthlyRows[0].includes('人工确认备注'));assert.equal(sheet['!autofilter'].ref,'A1:R'+monthlyRows.length);
 for(const name of Object.keys(expected)){const selected=monthlyRows.filter(row=>row[3]===name);assert(selected.length>0);for(const row of selected)assert.equal(row[17],expected[name]);}
 for(const name of ['人工保留多行','人工保留无理由','自动一致','仅补充说明','人工补入']){const r=data.records.find(r=>r.supplier===name),row=monthlyRows.find(row=>row[3]===name);assert.equal(row[7],r.amount);assert.equal(row[15],r.notes);assert.match(row[13],/\.xlsx/);}
 assert.match(monthlyRows.find(row=>row[3]==='人工保留多行')[16],/已确认保留/,'原核对处理说明仍保留');
 assert.equal(monthlyRows.find(row=>row[3]==='人工剔除'&&row[13].includes('ledger.xlsx'))[16].split('\n')[0],'已剔除');
 for(const output of [book,monthly])for(const s of Object.values(output.Sheets))for(const [address,value]of Object.entries(s))if(!address.startsWith('!'))assert.equal(value.f,undefined);
 assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(decisions),saved);assert.equal(JSON.stringify(inputs),sourceBefore);
});

test('按所选月份分别下载原页面17列并追加备注，完整日期原生格式，金额零负数和仅手工行准确',async()=>{
 const inputs=exportInputs([
  exportRow({supplier:'甲',amount:591517.5,summary:'货款',oa:'A001'}),exportRow({supplier:'甲',amount:15000,summary:'售后费用',oa:'A002'}),
  exportRow({supplier:'乙',month:'2027-01-05',amount:0}),exportRow({supplier:'丙',month:'2027年1月',amount:-12.34}),
  exportRow({supplier:'丁',month:null,amount:22}),exportRow({supplier:'戊',month:'2026-02-30',amount:9.9})
 ],[],[exportRow({supplier:'仅手工供应商',subject:'杭州国源养老科技有限公司',amount:7,summary:'=1+1',notes:'手工原备注',oa:'MAN007'})]);
 const initial=exportBuild(inputs);assert.equal(initial.canExport,false);await assert.rejects(Export(initial),/付款日期|未完成.*核对/);
 const invalidDates=Object.fromEntries(initial.records.filter(r=>['丙','丁','戊'].includes(r.supplier)).map(r=>[r.id,{excluded:'是',reason:'缺少准确付款日期，明确暂不纳入'}]));
 const {data,decisions}=confirmedExport(inputs,invalidDates),before=JSON.stringify(data),sourceBefore=JSON.stringify(inputs),choices=Export.months(data,decisions);
 assert.equal(data.canExport,true);assert.deepEqual(choices,[{key:'2026-12',label:'2026年12月',count:3},{key:'2027-01',label:'2027年1月',count:2},{key:'@undated',label:'月份待核对',count:2}]);
 const {book,zip}=await readMonths(data,['@undated','2027-01','2026-12','2026-12'],decisions);assert.deepEqual(book.SheetNames,['2026年12月','2027年1月','月份待核对']);
 const expected=Array.from(vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../quarter-budget-tool.js'),'utf8').match(/const previewHeaders = (\[[^\n]+\]);/)[1]));
 const styles=stylesFrom(await zip.file('xl/styles.xml').async('string'));
 for(const [index,name]of book.SheetNames.entries()){
  const sheet=book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}),content=await xml(zip,index+1);assert.deepEqual(rows[0],[...expected,'备注']);assert.equal(rows.length,choices[index].count+1);assert.equal(sheet['!ref'],'A1:R'+rows.length);assert.equal(sheet['!autofilter'].ref,sheet['!ref']);assert.equal(sheet.S1,undefined);assert(!rows.some(r=>r.includes('合计')));
  assert.match(content,/<pane[^>]*ySplit="1"[^>]*topLeftCell="A2"[^>]*state="frozen"/);assert.doesNotMatch(content,/<filterColumn\b|hidden="1"|<tableParts\b|<mergeCells\b/);assert.match(styleAt(content,styles,'A2').xf,/horizontal="center" vertical="center" wrapText="1"/);assert.match(styleAt(content,styles,'Q2').border,/style="thin"/);
  for(const [address,c]of Object.entries(sheet))if(!address.startsWith('!'))assert.equal(c.f,undefined);
 }
 assert(!Object.keys(zip.files).some(name=>name.startsWith('xl/tables/')));
 const dec=book.Sheets['2026年12月'],decRows=X.utils.sheet_to_json(dec,{header:1,defval:''}),manualIndex=decRows.findIndex(r=>r[3]==='仅手工供应商'),manual=decRows[manualIndex];
 assert.deepEqual(decRows.slice(1).filter(r=>r[3]==='甲').map(r=>r[7]),[591517.5,15000]);assert.deepEqual(manual.slice(9,13),[0,7,-7,'仅手工有']);assert.equal(manual[4],'杭州国源养老科技有限公司','已明确剔除的审计行保留原主体文字');assert.equal(manual[6],'=1+1');assert.equal(manual[13],'');assert.match(manual[14],/manualBudget.xlsx.*Sheet1.*第2行/);assert.match(manual[15],/手工原备注/);assert.match(manual[16],/已剔除/);assert.equal(dec['I'+(manualIndex+1)].t,'n');assert.equal(dec['I'+(manualIndex+1)].z,'yyyy"年"mm"月"dd"日"');assert.equal(dec['I'+(manualIndex+1)].w,'2026年12月18日');
 const jan=book.Sheets['2027年1月'],janRows=X.utils.sheet_to_json(jan,{header:1,defval:''});assert.deepEqual(janRows.slice(1).map(r=>r[7]),[0,-12.34]);assert.equal(jan.H2.t,'n');assert.equal(jan.I2.t,'n');assert.equal(jan.I2.z,'yyyy"年"mm"月"dd"日"');assert.equal(jan.I2.w,'2027年01月05日');assert.equal(jan.I3.v,'2027年1月');assert.equal(jan.I3.t,'s');assert.equal(jan.K2.v,'');assert.equal(jan.L2.v,'');
 const unknown=book.Sheets.月份待核对;assert.equal(unknown.A2.v,'月份待核对');assert.equal(unknown.I2.v,'');assert.equal(unknown.I3.v,'2026-02-30');assert.equal(unknown.I3.t,'s');
 assert.deepEqual((await readMonths(data,['2027-01'])).book.SheetNames,['2027年1月']);assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(inputs),sourceBefore);
});

test('明确合并保留空日期台账可先下载月份待核对，补填后移到对应月份且原日期仍空白',async()=>{
 const values={supplier:'衡水缦德莱',amount:14892,summary:'2026.10月货款'},inputs=exportInputs([exportRow({...values,month:null}),exportRow({supplier:'其他十二月供应商',amount:8})],[exportRow({...values,category:'正常付款-预估付款'})],[exportRow({...values,category:'正常付款-预估付款'})]),initial=exportBuild(inputs),group=Core.duplicateReviewGroups(initial)[0],kept=group.records.find(r=>r.source.role==='ledger');
 const selected=Core.applyDuplicateReviewDecision(initial,{},group.id,'keep:'+kept.id),missing=confirmedExport(inputs,selected);
 assert.equal(missing.data.canExport,false);await assert.rejects(Export(missing.data,{decisions:missing.decisions}),/付款日期|未完成.*核对/);const undated=(await readMonths(missing.data,['@undated'],missing.decisions)).book.Sheets.月份待核对;
 assert.equal(undated.I2.v,'');assert.equal(undated.H2.v,14892);assert.match(undated.Q2.v,/预计付款日期待补填/);assert.match(undated.Q2.v,/合并来源/);
 selected[kept.id].estimatedPaymentDate='2026-12-25';
 const {decisions,data}=confirmedExport(inputs,selected),before=JSON.stringify(data),saved=JSON.stringify(decisions);assert.equal(data.canExport,true);assert.deepEqual(Export.months(data,decisions).map(m=>[m.key,m.count]),[['2026-12',2]]);
 const {book}=await readMonths(data,['2026-12'],decisions),sheet=book.Sheets['2026年12月'],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}),rowIndex=rows.findIndex(row=>row[3]===values.supplier),keptRow=rows[rowIndex];assert.equal(sheet['!ref'],'A1:R3');assert.equal(keptRow[0],'2026年12月');assert.equal(sheet['I'+(rowIndex+1)].w,'2026年12月25日');assert.deepEqual(keptRow.slice(7,8),[14892]);assert.deepEqual(keptRow.slice(9,13),[14892,14892,0,'一致']);assert.equal(keptRow[16].split('\n')[0],'已确认保留');assert.doesNotMatch(keptRow[16],/已合并，保留本来源|不合并，各自保留/);assert.match(keptRow[16],/合并来源/);for(const role of ['ledger','budget','manualBudget'])assert(keptRow[16].includes(role+'.xlsx'));assert.equal(keptRow[17],decisions[kept.id].reason.trim());
 const full=(await read(data,{decisions})).book.Sheets.付款汇总明细,fullRows=X.utils.sheet_to_json(full,{header:1,defval:''}).filter(row=>row[1]===values.supplier);assert.equal(fullRows.length,3);assert.equal(fullRows.filter(row=>row[12]).length,1);assert.match(fullRows.find(row=>row[11]==='否')[12],/人工确认同笔款项，仅保留：ledger\.xlsx/);assert(fullRows.filter(row=>row[11]==='是').every(row=>row[12]===''));
 const effective=data.records.find(r=>r.id===kept.id);assert.equal(effective.originalPaymentTime,'');assert.equal(effective.paymentTime,'2026-12-25');assert.equal(effective.monthKey,'2026-12');assert.equal(effective.originalMonthKey,'');assert.equal(inputs.ledger.book.Sheets.正常付款.A2?.v,undefined);assert.equal(data.summary.totals.totalCents,1490000);assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(decisions),saved);
 const distinct=Core.applyDuplicateReviewDecision(initial,{},group.id,'separate');distinct[kept.id].estimatedPaymentDate='2026-12-25';const {decisions:separate,data:separated}=confirmedExport(inputs,distinct),separateBook=(await readMonths(separated,['2026-12'],separate)).book;assert.equal(separateBook.Sheets['2026年12月']['!ref'],'A1:R5');const separateRows=X.utils.sheet_to_json(separateBook.Sheets['2026年12月'],{header:1,defval:''}).filter(r=>r[3]===values.supplier);assert.equal(separateRows.length,3);assert(separateRows.every(r=>r[16].split('\n')[0]==='已确认保留'));assert(separateRows.every(r=>!r[16].includes('不合并，各自保留')));
});

test('按月下载保留已剔除空金额与手工决定，手工原基准不删除且不会重复输出审计行',async()=>{
 const inputs=exportInputs([exportRow({supplier:'空金额供应商',amount:null,month:'2027-01-01'})],[],[exportRow({supplier:'仅手工供应商',amount:0,notes:'零金额原说明'})]),initial=exportBuild(inputs),ledgerId=initial.records[0].id,manualId=initial.manualRecords[0].id;
 for(const excluded of ['否','是']){
  const decisions={[ledgerId]:{excluded:'是',reason:'缺少金额暂不纳入'},[manualId]:{excluded,reason:'手工决定说明'}},data=exportBuild(inputs,decisions);assert.equal(data.canExport,true);assert.deepEqual(Export.months(data,decisions).map(m=>[m.key,m.count]),[['2026-12',1],['2027-01',1]]);
  const {book}=await readMonths(data,['2026-12','2027-01'],decisions),dec=book.Sheets['2026年12月'],jan=book.Sheets['2027年1月'];assert.equal(dec['!ref'],'A1:R2');assert.deepEqual([dec.H2.v,dec.J2.v,dec.K2.v,dec.L2.v],[0,0,0,0]);assert.match(dec.Q2.v,excluded==='否'?/已确认保留/:/已剔除/);assert.match(dec.Q2.v,/手工决定说明/);assert.match(dec.P2.v,/零金额原说明/);assert.equal(jan.H2.v,'');assert.equal(jan.H2.t,'s');assert.equal(jan.J2.v,0);assert.equal(jan.K2.v,'');assert.equal(jan.L2.v,'');assert.match(jan.Q2.v,/已剔除/);assert.match(jan.Q2.v,/缺少金额暂不纳入/);
 }
});

test('手工明确正常付款-预估付款在预算起月和下一月均保留，按月导出系统金额只计一次',async()=>{
 const category='正常付款-预估付款',inputs=exportInputs([],[],[
  exportRow({category,supplier:'手工预估供应商',month:'2026-12-20',amount:300,notes:'本月手工预估原备注'}),
  exportRow({category,supplier:'手工预估供应商',month:'2027-01-18',amount:450,notes:'下月手工预估原备注'})
 ]),original=JSON.stringify(inputs),data=exportBuild(inputs),before=JSON.stringify(data);
 assert.equal(data.canExport,true);assert.equal(data.records.length,2);assert(data.records.every(r=>r.source.role==='manualBudget'&&r.isForecast&&r.category===category));assert.equal(data.summary.totals.totalCents,75000);assert.deepEqual(Export.months(data).map(m=>[m.key,m.count]),[['2026-12',1],['2027-01',1]]);
 const {book}=await readMonths(data,['2026-12','2027-01']);assert.deepEqual(book.SheetNames,['2026年12月','2027年1月']);
 for(const [name,amount,date,sourceRow,note]of [['2026年12月',300,'2026年12月20日',2,'本月手工预估原备注'],['2027年1月',450,'2027年01月18日',3,'下月手工预估原备注']]){
  const s=book.Sheets[name];assert.equal(s['!ref'],'A1:R2');assert.equal(s.B2.v,category);assert.equal(s.D2.v,'手工预估供应商');assert.equal(s.H2.v,amount);assert.equal(s.H2.t,'n');assert.equal(s.J2.v,amount);assert.equal(s.I2.t,'n');assert.equal(s.I2.z,'yyyy"年"mm"月"dd"日"');assert.equal(s.I2.w,date);assert.equal(s.N2.v,'manualBudget.xlsx / Sheet1 / 第'+sourceRow+'行');assert(s.P2.v.includes(note));
 }
 assert.deepEqual([book.Sheets['2026年12月'].K2.v,book.Sheets['2026年12月'].L2.v,book.Sheets['2026年12月'].M2.v],[300,0,'一致']);assert.equal(book.Sheets['2027年1月'].K2.v,'');assert.equal(book.Sheets['2027年1月'].M2.v,'非对比月份');assert.equal(book.Sheets['2026年12月'].J2.v+book.Sheets['2027年1月'].J2.v,750);assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(inputs),original);
});

test('中间价按北京时间选最近已公布的 USD/CNY，拒绝错误币对、无效报价或过期数据',()=>{
 const data={head:{rep_code:'200'},data:{searchlist:['EUR/CNY','USD/CNY']},records:[
  {date:'2026-12-25',values:['7.1','6.7004']},{date:'2026-12-28',values:['7.2','6.7017']},{date:'2026-12-24',values:['7.1','6.7040']}
 ]};
 for(const day of ['2026-12-25','2026-12-26','2026-12-27'])assert.deepEqual(Core.usdQuote(data,day),{date:'2026-12-25',rate:'6.7004'});
 for(const day of ['2026-12-28','2026-12-29'])assert.deepEqual(Core.usdQuote(data,day),{date:'2026-12-28',rate:'6.7017'});
 for(const day of ['2026-12-23','2027-02-01','2026-02-29'])assert.throws(()=>Core.usdQuote(data,day),/中间价/);
 for(const patch of [{head:{rep_code:'500'}},{data:{searchlist:['CNY/USD']}},{data:{searchlist:'USD/CNY'}},{records:[{date:'2026-12-28',values:'6.7017'}]},{records:[]},{}]){
  const input={...data,...patch};
  if(!Object.keys(patch).length)input.records=[{date:'2026-12-28',values:['7.2','0']},data.records[0]];
  assert.throws(()=>Core.usdQuote(input,'2026-12-28'),/中间价/);
 }
});

test('美元按分精确四舍五入，保留空金额、零、负值和原币核对结果',()=>{
 const quote={date:'2026-12-28',rate:'7.5000'};
 const row={currency:'USD',cents:1,systemCents:1,manualCents:2,systemRecordId:'s',manualRecordId:'m',status:'金额差异'};
 const projected=Core.rmbRow(row,quote);
 assert.deepEqual([projected.systemCents,projected.manualCents,projected.differenceCents,projected.status],[8,15,-7,'金额差异']);
 assert.match(projected.exchangeNote,/手工预算.*0\.02.*0\.15/);
 for(const [cents,value] of [[-1,-8],[0,0],[null,null]])assert.equal(Core.rmbRow({...row,cents},quote).cents,value);
 for(const rate of ['',0,-1,'NaN','1e2','6.123456789'])assert.throws(()=>Core.rmbRow(row,{...quote,rate}),/中间价/);
 assert.throws(()=>Core.rmbRow({...row,cents:Number.MAX_SAFE_INTEGER},quote),/安全统计范围/);
});

test('完整明细、付款汇总、手工对比和月度明细统一人民币，逐笔折算后汇总，保留人工备注与原币',async()=>{
 const quote={date:'2026-12-28',rate:'6.7017'};
 const usd=exportRow({supplier:'外币甲',amount:'$107,748.07'}),credit=exportRow({supplier:'外币乙',amount:'-$8.07'}),cny=exportRow({supplier:'人民币甲',amount:70});
 for(const list of [[usd,credit],[usd,credit,cny]]){
  const data=exportBuild(exportInputs(list,[],list)),snapshot=JSON.stringify(data);
  const decisions={[data.records[0].id]:{excluded:'否',reason:'保留我的备注'}};
  await assert.rejects(Export(data),/中间价/);
  await assert.rejects(Export.byMonth(data,{months:['2026-12']}),/中间价/);
  const {book}=await read(data,{quote,decisions});
  const detail=book.Sheets.付款汇总明细,summary=book.Sheets.付款预算汇总,compare=book.Sheets.下月预算对比;
  assert.equal(detail.F2.t,'n');assert.equal(detail.F2.v,722095.24);assert.equal(detail.F2.z,'0.00');
  assert.equal(detail.F3.v,-54.08);assert.equal(detail.F3.z,detail.F2.z);
  assert.match(detail.M2.v,/保留我的备注\n美元 \$107,748\.07.*2026-12-28.*6\.7017.*人民币 722,095\.24/);
  assert.match(detail.I2.v,/原备注/);
  const rows=s=>X.utils.sheet_to_json(s,{header:1,defval:''});
  const totals=rows(summary).filter(row=>row[0]==='合计'),sum=list.includes(cny)?722111.16:722041.16;
  assert.equal(totals.length,2);assert.equal(totals[0][2],sum);assert.equal(totals[1][1],sum);
  assert.deepEqual(rows(compare).find(r=>r[1]==='合计').slice(4,7),[sum,sum,0]);
  assert.equal(compare['!autofilter'].ref,'A1:K'+(list.length+1));
  assert.equal(compare.K1.v,'备注');assert.match(rows(compare).find(r=>r[1]==='外币甲')[10],/美元.*人民币/);
  const month=X.read(await Export.byMonth(data,{months:['2026-12'],quote,decisions}),{type:'array',cellNF:true}).Sheets['2026年12月'];
  const index=rows(month).findIndex(r=>r[3]==='外币甲')+1;
  for(const col of ['H','J','K','L'])assert.equal(month[col+index].z,detail.F2.z);
  assert.deepEqual(rows(month)[index-1].slice(9,13),[722095.24,722095.24,0,'一致']);
  assert.equal(month['R'+index].v,detail.M2.v);assert.equal(JSON.stringify(data),snapshot);
 }
});

test('纯人民币月份不依赖中间价，美元月和瑞朗德分表折算已支付与剩余金额',async()=>{
 const data=result([record({currency:'USD',subject:'瑞朗德',status:'已支付',amount:0.01,cents:1}),
  record({id:'r2',currency:'USD',amount:0.01,cents:1}),record({id:'r3',monthKey:'2026-12',paymentTime:'2026-12-01'})]);
 data.canExport=true;
 const quote={date:'2026-12-28',rate:'7.5'};
 const report=Core.rmbReport(data,quote);
 assert.deepEqual(report.summary.totals,{totalCents:10016,paidCents:8,remainingCents:10008});
 assert.equal((await readMonths(data,['2026-12'])).book.Sheets['2026年12月'].H2.v,100);
 const {book}=await read(data,{quote});
 assert.equal(book.Sheets['2026年11月-瑞朗德'].F2.v,0.08);
 assert.match(book.Sheets['2026年11月-瑞朗德'].M2.v,/美元.*0\.01.*人民币.*0\.08/);
});
test('按月明细允许未确认差异和待补日期，保留手工基准、零金额和当前选择，完整下载仍拦截',async()=>{
 const inputs=exportInputs(
  [exportRow({supplier:'差异甲',amount:25}),exportRow({supplier:'零金额',amount:0}),exportRow({supplier:'跨年',month:'2027年1月'})],
  [],[exportRow({supplier:'差异甲',amount:20}),exportRow({supplier:'仅手工乙',amount:9})]);
 const data=exportBuild(inputs),snapshot=JSON.stringify(data);
 assert.equal(data.canExport,false);assert.equal(data.pendingComparisonCount,3);
 await assert.rejects(Export(data),/未完成.*核对/);
 const {book}=await readMonths(data,['2026-12']);
 assert.deepEqual(book.SheetNames,['2026年12月']);
 const sheet=book.Sheets['2026年12月'],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}).slice(1);
 assert.equal(sheet['!autofilter'].ref,'A1:R4');
 for(const [supplier,expected] of [['差异甲',[25,20,5,'金额差异']],['仅手工乙',[0,9,-9,'仅手工有']],['零金额',[0,0,0,'仅系统有']]]){
  const row=rows.find(r=>r[3]===supplier);
  assert.deepEqual(row.slice(9,13),expected);assert.match(row[16],/待确认/);assert.equal(row[17],'');
 }
 const jan=data.records.find(r=>r.supplier==='跨年'),decisions={[jan.id]:{estimatedPaymentDate:''}};
 const january=(await readMonths(data,['2027-01'],decisions)).book.Sheets['2027年1月'];
 assert.equal(january.I2.v,'2027年1月');assert.match(january.Q2.v,/预计付款日期待补填/);
 assert.equal(JSON.stringify(data),snapshot);
 await assert.rejects(Export(data),/未完成.*核对/);
});
test('按月核对明细标明异常金额，不把账期、空金额当作零，也不允许下载不完整汇总',async()=>{
 const data=exportBuild(exportInputs(
  [exportRow({month:'2027-01-01',supplier:'下一月空金额',amount:null})],[],
  [exportRow({supplier:'错列',amount:'票到30天',category:'正常付款-预估付款'}),exportRow({supplier:'手工缺金额',amount:null})]));
 assert.equal(data.canExport,false);assert.equal(Export.canDownloadMonthly(data),true);
 await assert.rejects(Export(data),/未完成.*核对/);
 const {book}=await readMonths(data,['2026-12','2027-01']);
 const rows=X.utils.sheet_to_json(book.Sheets['2026年12月'],{header:1,defval:''});
 assert.deepEqual(rows.find(r=>r[3]==='错列').slice(7,13),['票到30天',new Date(2026,11,18),'金额待核对','金额待核对','金额待核对','金额待核对']);
 assert.deepEqual(rows.find(r=>r[3]==='手工缺金额').slice(9,13),[0,'金额待核对','金额待核对','金额待核对']);
 const jan=book.Sheets['2027年1月'];assert.equal(jan.J2.v,'金额待核对');assert.match(jan.Q2.v,/金额待核对/);
});
test('月份空选或无效拒绝，部分月份下载仍拦截文件错误、金额溢出与过期选择',async()=>{
 const {data}=confirmedExport(exportInputs([exportRow()]));assert.deepEqual(Export.months(null),[]);
 for(const months of [undefined,[],[''],['2026-13'],['2027-01'],['@undated'],['2026-12',null],'2026-12'])await assert.rejects(Export.byMonth(data,{months}),/至少选择|月份无效/);
 for(const changed of [{canExport:false},{canExport:undefined},{issues:[{blocking:true,resolved:false}]}])await assert.rejects(Export.byMonth({...data,...changed},{months:['2026-12']}),/未完成.*核对/);
 const invalid=exportBuild(exportInputs([exportRow({oa:'ERR01',amount:6e13}),exportRow({oa:'ERR02',amount:6e13})]));await assert.rejects(Export.byMonth(invalid,{months:['2026-12']}),/未完成.*核对/);
 const wrongTotals=structuredClone(data);wrongTotals.summary.totals.totalCents=null;await assert.rejects(Export.byMonth(wrongTotals,{months:['2026-12']}),/汇总金额无效/);
 const stale={[data.records[0].id]:{excluded:'是',reason:'新选择尚未计算'}};await assert.rejects(Export.byMonth(data,{months:['2026-12'],decisions:stale}),/选择已变化/);
 const noRows=exportBuild(exportInputs());assert.deepEqual(Export.months(noRows),[]);await assert.rejects(Export.byMonth(noRows,{months:['2026-12']}),/月份无效/);
});

test('按月下载支持1904来源的真实日期，浏览器API与旧导出同时可用',async()=>{
 const inputs=exportInputs([exportRow({month:44912})]);inputs.ledger.book.Workbook={WBProps:{date1904:true}};const {data}=confirmedExport(inputs);assert.equal(data.records[0].paymentTime,'2026-12-18');
 const context={XLSX:X,JSZip:Zip,QuarterBudgetCore:Core};vm.runInNewContext(fs.readFileSync(path.join(__dirname,'../quarter-budget-export.js'),'utf8'),context);assert.equal(typeof context.QuarterBudgetExport.byMonth,'function');assert.equal(typeof context.QuarterBudgetExport.months,'function');
 const bytes=await context.QuarterBudgetExport.byMonth(data,{months:['2026-12']}),book=X.read(bytes,{type:'array',cellNF:true});assert.deepEqual(book.SheetNames,['2026年12月']);assert.equal(book.Sheets['2026年12月'].I2.v,46374);assert.equal(book.Sheets['2026年12月'].I2.z,'yyyy"年"mm"月"dd"日"');assert.equal(book.Sheets['2026年12月'].I2.w,'2026年12月18日');assert.equal(data.records[0].month,44912);
 const old=X.read(await context.QuarterBudgetExport(data),{type:'array'});assert.deepEqual(old.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比']);assert.equal(old.Sheets.付款汇总明细['!ref'],'A1:M2');
});

function ruilangdeExportFixture(){
 const ledger=[
  exportRow({supplier:'供应商名字含瑞朗德',subject:'国源',oa:'RLDTEST001',amount:100.25,notes:'普通主体原备注'}),
  exportRow({supplier:'简称零金额',subject:'瑞朗德',oa:'RLDTEST002',amount:0,notes:'简称原备注'}),
  exportRow({supplier:'科技全称负金额',subject:'河北瑞朗德医疗器械科技有限公司',oa:'RLDTEST003',amount:-12.34,status:'已支付',notes:'负金额原备注'}),
  exportRow({supplier:'集团全称关联款',subject:'河北瑞朗德医疗器械科技集团有限公司',oa:'RLDTEST004',amount:23.45,notes:'关联款原备注'}),
  exportRow({supplier:'规范化主体',subject:'　瑞 朗 德　',oa:'RLDTEST005',amount:30,notes:'兼容汉字及空白'}),
  exportRow({supplier:'非精确主体',subject:'瑞朗德分公司',oa:'RLDTEST006',amount:40,summary:'摘要含瑞朗德',notes:'备注也含瑞朗德'}),
  exportRow({supplier:'跨年已付款',subject:'瑞朗德',oa:'RLDTEST007',month:'2027-01-05',amount:50,status:'已支付',notes:'一月已付备注'}),
  exportRow({supplier:'跨年普通主体',subject:'国源',oa:'RLDTEST008',month:'2027-01-06',amount:66,notes:'一月普通原备注'}),
  exportRow({supplier:'缺月删除审计',subject:'瑞朗德',oa:'RLDTEST009',month:null,amount:7,excluded:'是',notes:'来源明确不纳入'}),
  exportRow({supplier:'同月删除审计',subject:'瑞朗德',oa:'RLDTEST010',amount:8,excluded:'是',notes:'删除仍保留原行'})
 ];
 const inputs=exportInputs(ledger),sourceBefore=JSON.stringify(inputs),{data,decisions}=confirmedExport(inputs);
 data.records.find(r=>r.supplier==='集团全称关联款').related=true;
 const expected=new Map([
  ['供应商名字含瑞朗德','普通'],['简称零金额','2026年12月-瑞朗德'],['科技全称负金额','2026年12月-瑞朗德'],['集团全称关联款','2026年12月-瑞朗德'],['规范化主体','2026年12月-瑞朗德'],['非精确主体','普通'],['跨年已付款','2027年1月-瑞朗德'],['跨年普通主体','普通'],['缺月删除审计','月份待核对-瑞朗德'],['同月删除审计','2026年12月-瑞朗德']
 ]);
 assert.equal(data.canExport,true);return {inputs,sourceBefore,data,decisions,expected};
}
test('完整下载按瑞朗德精确付款主体和月份拆13列，普通主体留原表且汇总对比不变',async()=>{
 const {inputs,sourceBefore,data,decisions,expected}=ruilangdeExportFixture(),before=JSON.stringify(data),saved=JSON.stringify(decisions),{book,zip}=await read(data,{decisions});
 assert.deepEqual(book.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比','2026年12月-瑞朗德','2027年1月-瑞朗德','月份待核对-瑞朗德']);
 const detailNames=['付款汇总明细','2026年12月-瑞朗德','2027年1月-瑞朗德','月份待核对-瑞朗德'],seen=[],styles=stylesFrom(await zip.file('xl/styles.xml').async('string'));
 for(const name of detailNames){
  const sheet=book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}),content=await xml(zip,book.SheetNames.indexOf(name)+1);
  assert.equal(rows[0].length,13);assert.equal(rows[0][8],'备注与处理依据');assert.equal(rows[0][12],'备注');assert.equal(sheet['!ref'],'A1:M'+rows.length);assert.equal(sheet['!autofilter'].ref,sheet['!ref']);assert.match(content,/<pane[^>]*ySplit="1"[^>]*state="frozen"/);assert(rows.length>1);
  for(const [index,row]of rows.slice(1).entries()){
   const r=data.records.find(r=>r.supplier===row[1]),number=index+2;assert(r);seen.push(r.id);assert.equal(expected.get(r.supplier)==='普通'?'付款汇总明细':expected.get(r.supplier),name);assert.equal(row[2],r.subject);assert.equal(row[5],r.amount);assert.equal(row[8],r.notes);assert.equal(row[11],r.excluded);assert.equal(row[12],decisions[r.id]?.excluded==='否'?decisions[r.id].reason.trim():'');assert.equal(sheet['F'+number].t,'n');assert.equal(sheet['F'+number].z,'0.00');
   if(r.paymentTime){assert.equal(sheet['G'+number].t,'n');assert.equal(sheet['G'+number].z,'yyyy"年"mm"月"dd"日"');}else assert.equal(sheet['G'+number].v,'');
   for(let col=0;col<13;col++){const red=r.related||r.excluded==='是'||r.status==='已支付'&&[5,7].includes(col);assert.equal(styleAt(content,styles,X.utils.encode_col(col)+number).color,red?'FFFFC7CE':'FFFFFFFF',r.supplier+' '+col);}
  }
 }
 assert.deepEqual(seen.sort(),data.records.map(r=>r.id).sort());assert.equal(new Set(seen).size,data.records.length);
 const totals=X.utils.sheet_to_json(book.Sheets.付款预算汇总,{header:1,defval:''}).filter(row=>row[0]==='合计'),target=['totalCents','paidCents','remainingCents'].map(k=>data.summary.totals[k]/100);assert.deepEqual(totals[0].slice(2,5),target);assert.deepEqual(totals[1].slice(1,4),target);
 const comp=X.utils.sheet_to_json(book.Sheets.下月预算对比,{header:1,defval:''});assert.equal(comp.length,data.comparison.rows.length+2);assert.deepEqual(comp.at(-1).slice(4,7),['systemCents','manualCents','differenceCents'].map(k=>data.comparison.totals[k]/100));
 for(const sheet of Object.values(book.Sheets))for(const [address,cell]of Object.entries(sheet))if(!address.startsWith('!'))assert.equal(cell.f,undefined);
 assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(decisions),saved);assert.equal(JSON.stringify(inputs),sourceBefore);
});
test('按月下载瑞朗德独立18列，月份选择不扩展、无空分组且金额日期样式按原行对应',async()=>{
 const {inputs,sourceBefore,data,decisions,expected}=ruilangdeExportFixture(),before=JSON.stringify(data),choices=Export.months(data,decisions),{book,zip}=await readMonths(data,['@undated','2027-01','2026-12','2026-12'],decisions);
 assert.deepEqual(choices.map(r=>[r.key,r.count]),[['2026-12',7],['2027-01',2],['@undated',1]]);
 assert.deepEqual(book.SheetNames,['2026年12月','2026年12月-瑞朗德','2027年1月','2027年1月-瑞朗德','月份待核对-瑞朗德']);assert(!book.Sheets.月份待核对);
 const seen=[],styles=stylesFrom(await zip.file('xl/styles.xml').async('string'));
 for(const name of book.SheetNames){
  const sheet=book.Sheets[name],rows=X.utils.sheet_to_json(sheet,{header:1,defval:''}),content=await xml(zip,book.SheetNames.indexOf(name)+1);assert.equal(rows[0].length,18);assert.equal(rows[0][15],'备注与处理依据');assert.equal(rows[0][17],'备注');assert.equal(sheet['!ref'],'A1:R'+rows.length);assert.equal(sheet['!autofilter'].ref,sheet['!ref']);assert(rows.length>1);assert.match(content,/<pane[^>]*ySplit="1"[^>]*state="frozen"/);
  for(const [index,row]of rows.slice(1).entries()){
   const r=data.records.find(r=>r.supplier===row[3]),number=index+2,c=data.comparison.rows.find(c=>c.systemRecordId===r.id),target=expected.get(r.supplier)==='普通'?Core.monthLabel(r):expected.get(r.supplier);seen.push(r.id);assert.equal(name,target);assert.equal(row[4],r.subject);assert.equal(row[7],r.amount);assert.equal(row[9],r.excluded==='是'?0:r.amount);assert.equal(row[15],r.notes);assert.equal(row[17],decisions[r.id]?.excluded==='否'?decisions[r.id].reason.trim():'');assert.equal(sheet['H'+number].t,'n');assert.equal(sheet['H'+number].z,'0.00');
   if(r.paymentTime){assert.equal(sheet['I'+number].t,'n');assert.equal(sheet['I'+number].z,'yyyy"年"mm"月"dd"日"');}else assert.equal(sheet['I'+number].v,'');
   if(r.excluded==='是')assert.match(row[16],/已剔除/);
   for(let col=0;col<18;col++){const red=r.related||r.excluded==='是'||r.status==='已支付'&&[7,16].includes(col)||c&&c.status!=='一致';assert.equal(styleAt(content,styles,X.utils.encode_col(col)+number).color,red?'FFFFC7CE':'FFFFFFFF',r.supplier+' '+col);}
  }
 }
 assert.deepEqual(seen.sort(),data.records.map(r=>r.id).sort());assert.equal(new Set(seen).size,data.records.length);
 assert.deepEqual((await readMonths(data,['2027-01'],decisions)).book.SheetNames,['2027年1月','2027年1月-瑞朗德']);assert.deepEqual((await readMonths(data,['@undated'],decisions)).book.SheetNames,['月份待核对-瑞朗德']);
 const plain=confirmedExport(exportInputs([exportRow({subject:'国源',supplier:'瑞朗德仅在供应商名中'})]));assert.deepEqual((await readMonths(plain.data,['2026-12'],plain.decisions)).book.SheetNames,['2026年12月']);
 assert.equal(JSON.stringify(data),before);assert.equal(JSON.stringify(inputs),sourceBefore);
});
test('瑞朗德仅手工基准与跨月补入分别保留原月和新月，两个入口系统金额不重复',async()=>{
 const category='正常付款-正常对账表',shared={supplier:'仅手工基准',subject:'瑞朗德',oa:'RLD-BASE001',amount:7,category},inputs=exportInputs([exportRow({...shared,notes:'删除的台账原行'})],[],[exportRow({...shared,notes:'仅手工原基准备注'}),exportRow({supplier:'跨月手工瑞朗德',subject:'河北瑞朗德医疗器械科技有限公司',month:'2026年12月',amount:123.45,category,notes:'跨月手工原备注'})]),before=JSON.stringify(inputs),initial=exportBuild(inputs),ledgerId=initial.records[0].id,movedId=initial.manualRecords.find(r=>r.supplier==='跨月手工瑞朗德').id;
 const decisions={[ledgerId]:{excluded:'是',reason:'确认删除台账行'},[movedId]:{excluded:'否',reason:'纳入次月预算',estimatedPaymentDate:'2027-01-05'}},data=exportBuild(inputs,decisions),snapshot=JSON.stringify(data);assert.equal(data.canExport,true);assert.equal(data.summary.totals.totalCents,12345);assert.deepEqual(data.comparison.totals,{systemCents:0,manualCents:13045,differenceCents:-13045});
 const full=(await read(data,{decisions})).book;assert.equal(full.Sheets.付款汇总明细['!ref'],'A1:M1');assert.deepEqual(full.SheetNames,['付款汇总明细','付款预算汇总','下月预算对比','2026年12月-瑞朗德','2027年1月-瑞朗德']);assert.equal(full.Sheets['2026年12月-瑞朗德'].F2.v,7);assert.equal(full.Sheets['2026年12月-瑞朗德'].L2.v,'是');assert.equal(full.Sheets['2027年1月-瑞朗德'].F2.v,123.45);assert.equal(full.Sheets['2027年1月-瑞朗德'].G2.w,'2027年01月05日');assert.equal(full.Sheets['2027年1月-瑞朗德'].M2.v,'纳入次月预算');
 const {book}=await readMonths(data,['2026-12','2027-01'],decisions);assert.deepEqual(book.SheetNames,['2026年12月-瑞朗德','2027年1月-瑞朗德']);const dec=X.utils.sheet_to_json(book.Sheets['2026年12月-瑞朗德'],{header:1,defval:''}),jan=X.utils.sheet_to_json(book.Sheets['2027年1月-瑞朗德'],{header:1,defval:''});assert.equal(dec.length,4);assert.equal(jan.length,2);assert.equal(dec[0].length,18);assert.equal(jan[0].length,18);
 const only=dec.find(r=>r[3]==='仅手工基准'&&r[13]==='');assert(only);assert.deepEqual(only.slice(9,13),[0,7,-7,'仅手工有']);assert.match(only[14],/manualBudget.xlsx.*Sheet1.*第2行/);assert.match(only[15],/仅手工原基准备注/);
 const moved=dec.find(r=>r[3]==='跨月手工瑞朗德');assert.deepEqual(moved.slice(9,13),[0,123.45,-123.45,'仅手工有']);assert.equal(moved[8],'2026年12月');assert.equal(jan[1][3],'跨月手工瑞朗德');assert.equal(jan[1][9],123.45);assert.equal(jan[1][10],'');assert.equal(book.Sheets['2027年1月-瑞朗德'].I2.w,'2027年01月05日');assert.equal([...dec.slice(1),...jan.slice(1)].reduce((n,r)=>n+r[9],0),123.45);
 assert.deepEqual((await readMonths(data,['2027-01'],decisions)).book.SheetNames,['2027年1月-瑞朗德']);assert.equal(data.manualRecords[1].monthKey,'2026-12');assert.equal(JSON.stringify(inputs),before);assert.equal(JSON.stringify(data),snapshot);
});
