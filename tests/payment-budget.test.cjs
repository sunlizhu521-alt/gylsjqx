const {test}=require('node:test'),assert=require('node:assert/strict');
const C=require('../payment-core.js'),X=require('../vendor/xlsx.full.min.js');
const HEADERS=['供应商','付款主体','对公付款0A流程号','OA-申请付款金额'];
const entry=(supplier='供应商甲',subject='甲公司',oa='OA001',amount=100)=>[supplier,subject,oa,amount];
function book(rows=[entry()],headers=HEADERS,name='12月预算'){
 const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers,...rows]),name);return b;
}
const parse=(b,selected='')=>C.parseBudget(b,'预算.xlsx',X,selected);
const payment=(extra={})=>({'供应商全称':'供应商甲','付款主体':'甲公司','合同编号':'OA001','本次申请付款金额':100,...extra});
const match=(rows,extra={})=>C.matchBudget(payment(extra),parse(book(rows)));

test('预算按表头解析并保留行号、分精度、重复行和源表不变',()=>{
 const b=book([entry(),entry(),entry('供应商乙','乙公司','0000123','￥1,234.56')]),original=JSON.stringify(b),result=parse(b);
 assert.deepEqual(result.sheetNames,['12月预算']);assert.equal(result.sheetName,'12月预算');assert.deepEqual(result.errors,[]);assert.equal(result.rows.length,3);
 assert.deepEqual(result.rows[2],{supplier:'供应商乙',subject:'乙公司',oa:'0000123',amount:123456n,amountText:'1,234.56',source:{filename:'预算.xlsx',sheet:'12月预算',row:4}});
 assert.equal(JSON.stringify(b),original);
});
test('别名、表头位置和列位置变化仍正确，格式空列不扩展数据范围',()=>{
 const b=book([],['预算说明']),s=X.utils.aoa_to_sheet([['预算说明'],[],['申请付款金额',' 流程编码 ','付款主体','供应商名称'],[123,'OA01','甲公司','供应商甲'],[],[0,'OA02','甲公司','供应商乙']]);
 s['XFD1048576']={t:'z',s:{fill:{fgColor:{rgb:'FFFF00'}}}};s['!ref']='A1:XFD1048576';b.Sheets['12月预算']=s;
 const result=parse(b);assert.deepEqual(result.errors,[]);assert.deepEqual(result.rows.map(row=>[row.supplier,row.oa,row.amount,row.source.row]),[['供应商甲','OA01',12300n,4],['供应商乙','OA02',0n,6]]);
 for(const alias of ['对公付款OA流程号','对公付款OA号','付款OA号','流程编号','合同编号','合同号'])assert.deepEqual(parse(book([entry()],['供应商全称','付款主体',alias,'本次申请付款金额'])).errors,[]);
});
test('只一个预算候选自动选择，多个候选不任取，明确选择后只读该表',()=>{
 const b=book();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([HEADERS,entry('供应商乙','乙公司','OA002',200)]),'明年预算');X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['说明'],['无预算字段']]),'说明');
 const multiple=parse(b);assert.deepEqual(multiple.sheetNames,['12月预算','明年预算']);assert.equal(multiple.sheetName,'');assert.deepEqual(multiple.rows,[]);assert.deepEqual(multiple.errors,['请选择预算工作表']);
 const selected=parse(b,'明年预算');assert.deepEqual(selected.errors,[]);assert.equal(selected.rows.length,1);assert.equal(selected.rows[0].supplier,'供应商乙');assert.equal(selected.rows[0].source.sheet,'明年预算');
 assert.match(parse(b,'说明').errors.join(' '),/预算.xlsx \/ 说明.*缺少预算表头/);assert.equal(parse(b,'说明').rows.length,0);
 assert.match(parse(b,'不存在').errors[0],/工作表不存在/);
});
test('缺少或重复映射表头明确报错，不静默取一列',()=>{
 const missing=parse(book([entry()],HEADERS.slice(0,3)));assert.equal(missing.rows.length,0);assert.match(missing.errors[0],/必须包含.*OA-申请付款金额/);
 const b=book([[...entry(),200]],[...HEADERS,'申请付款金额']),duplicate=parse(b);assert.equal(duplicate.rows.length,0);assert.match(duplicate.errors[0],/第 1 行.*多个列/);
 assert.match(parse(X.utils.book_new()).errors[0],/未找到预算表头/);assert.match(parse(book([])).errors[0],/没有预算明细/);
});
test('必要列公式错误或缓存缺失阻断预算，空字符串有效缓存不会冒充缺失',()=>{
 for(const address of ['A2','B2','C2','D2'])for(const cell of [{t:'e',v:23,w:'#REF!'},{t:'n',f:'A99'},{t:'s',f:'A99'},{t:'z',f:'A99',v:''}]){
  const b=book();b.Sheets['12月预算'][address]=cell;const result=parse(b);assert.equal(result.rows.length,0,address);assert(result.errors.some(e=>e.includes('预算.xlsx / 12月预算!'+address)&&/公式错误或缺少有效计算结果/.test(e)));
 }
 const b=book();b.Sheets['12月预算'].D2={t:'n',f:'1-1',v:0};b.Sheets['12月预算'].C2={t:'s',f:'IF(TRUE,"","OA001")',v:''};
 const result=parse(b);assert.deepEqual(result.errors,[]);assert.equal(result.rows[0].amount,0n);assert.equal(result.rows[0].oa,'');
});
test('预算按十进制四舍五入到分，支持金额文本和公式结果，保留原值',()=>{
 const cases=[[183251.1159,18325112n],[178452.8285,17845283n],[719993.6856,71999369n],
  [1.005,101n],['¥1,234.9949',123499n],['1,234.995',123500n],[0,0n],[0.0049,0n],[1e-7,0n],
  ['0.005',1n],['1.001',100n],['999999999999.9949',99999999999999n]];
 const b=book(cases.map(([amount],i)=>entry('供应商甲','甲公司','OA'+i,amount)),HEADERS,'2027年1月');
 b.Sheets['2027年1月'].D5.f='1005/1000';
 const before=JSON.stringify(b),budget=C.parseBudget(b,'预算.xlsx',X,'','2027-01');
 assert.deepEqual(budget.errors,[]);
 assert.deepEqual(budget.rows.map(r=>r.amount),cases.map(([,expected])=>expected));
 assert.equal(C.matchBudget(payment({合同编号:'OA3',本次申请付款金额:1.01}),budget).status,'matched');
 assert.equal(C.matchBudget(payment({合同编号:'OA3',本次申请付款金额:1}),budget).status,'review');
 assert.equal(JSON.stringify(b),before);
});
test('不按零替代空白、非法或超限金额；异常所选表不返回可用部分',()=>{
 for(const amount of ['',null,'/',-1,-0.001,'1,23','1.0.1','1e5',true,Infinity,'999999999999.995','9999999999999']){
  const result=parse(book([entry(),entry('供应商乙','乙公司','OA002',amount)]));assert.equal(result.rows.length,0,String(amount));assert(result.errors.some(e=>e.includes('!D3')));
 }
});
test('减少行只跳过无OA且当期金额为空的历史对比记录，保留当期实填金额及零值',()=>{
 const b=book([
  [...entry('供应商甲','甲公司','/',null),'减少',14000],
  [...entry('供应商乙','乙公司','',null),'减少',115520],
  [...entry('供应商丙','丙公司','/',2000000),'减少',3000000],
  [...entry('供应商丁','丁公司','',0),'减少',100],
  entry()
 ],[...HEADERS,'','12月提交的预算'],'2027年1月');
 const before=JSON.stringify(b),result=C.parseBudget(b,'预算.xlsx',X,'','2027-01');
 assert.deepEqual(result.errors,[]);
 assert.deepEqual(result.skipped,[{sheet:'2027年1月',address:'D2',supplier:'供应商甲'},{sheet:'2027年1月',address:'D3',supplier:'供应商乙'}]);
 assert.deepEqual(result.rows.map(r=>[r.source.row,r.amount]),[[4,200000000n],[5,0n],[6,10000n]]);
 assert.equal(C.matchBudget(payment(),result).status,'matched');
 const skipped=C.matchBudget(payment({'供应商全称':'供应商乙','付款主体':'乙公司','合同编号':'','本次申请付款金额':115520}),result);
 assert.equal(skipped.status,'review');assert.deepEqual(skipped.candidates,[]);
 assert.equal(JSON.stringify(b),before);
});
test('缺少明确减少依据、有OA号、金额非法或公式异常时继续阻断，历史预算不能替代申请金额',()=>{
 const reduced=[...entry('供应商甲','甲公司','',null),'减少',14000],headers=[...HEADERS,'','12月提交的预算'];
 for(const [addr,cell] of [['F1','其他预算'],['E2','新增'],['F2',0],['F2','未知'],['C2','OA002'],['D2','非数字'],['D2',{t:'s',v:'',f:'IF(TRUE,"",1)'}],['D2',{t:'e',v:23}]]) {
  const b=book([reduced,entry()],headers);
  b.Sheets['12月预算'][addr]=typeof cell==='object'?cell:{t:typeof cell==='number'?'n':'s',v:cell};
  const result=parse(b);
  assert.equal(result.rows.length,0);assert.equal(result.skipped.length,0);
  assert.ok(result.errors.some(e=>e.includes('!D2')),addr);
 }
 assert.match(parse(book([reduced],headers)).errors[0],/没有预算明细/);
});
test('文本前导零和数字显示前导零保留，长数字编号精度异常必须修复',()=>{
 const b=book([entry('供应商甲','甲公司','00000123'),entry('供应商乙','乙公司',123)]);b.Sheets['12月预算'].C3.z='00000000';const original=JSON.stringify(b),result=parse(b);
 assert.deepEqual(result.errors,[]);assert.deepEqual(result.rows.map(r=>r.oa),['00000123','00000123']);assert.equal(JSON.stringify(b),original);
 for(const oa of [1000000000000000,Number.MAX_SAFE_INTEGER+1,12.3]){const result=parse(book([entry('供应商甲','甲公司',oa)]));assert.equal(result.rows.length,0);assert.match(result.errors[0],/!C2.*精度/);}
 assert.equal(match([entry('供应商甲','甲公司','00000123')],{合同编号:'00000123'}).status,'matched');assert.equal(match([entry('供应商甲','甲公司','00000123')],{合同编号:'123'}).status,'review');
});
test('有效OA优先且精确按分匹配；标准化仅影响OA与已存在主体别名，不改原记录',()=>{
 const budget=parse(book([entry('供应商甲','浙江迈德斯特医疗器械科技有限公司','ＭＤＳＴ－ＤＧＦＫ２０２６１２０１００１','0.10')])),record=payment({付款主体:'迈德斯特',合同编号:' mdst - dgfk20261201001 ',本次申请付款金额:.1}),source=JSON.stringify(record);
 const result=C.matchBudget(record,budget);assert.equal(result.status,'matched');assert.equal(result.method,'oa');assert.equal(result.candidates[0],budget.rows[0]);assert.equal(JSON.stringify(record),source);
 assert.equal(match([entry(' 供应商甲 ',' 甲公司 ','OA001',100)]).status,'matched');assert.equal(match([entry('供应商 甲')]).status,'review');
});
test('OA相同但供应商或付款主体不符时核对，禁止按其他名称匹配回退',()=>{
 for(const [supplier,subject]of [['另一供应商','甲公司'],['供应商甲','另一公司']]){
  const result=match([entry(supplier,subject),entry('供应商甲','甲公司','',100)]);assert.equal(result.status,'review');assert.equal(result.method,'oa');assert.equal(result.candidates.length,1);assert.match(result.reason,/OA号相同.*不一致/);
 }
});
test('双方有效OA冲突不回退，即使供应商主体金额完全相同',()=>{
 const result=match([entry('供应商甲','甲公司','OA002')]);assert.equal(result.status,'review');assert.equal(result.candidates.length,1);assert.match(result.reason,/OA001.*OA002.*不能按名称回退/);
});
test('任一侧或双方缺少有效OA号时，即使其余三项一致也须核对',()=>{
 for(const missing of ['', ' ', '/', '-', null, '未提交OA','未申请OA','未交OA','未申请','未提交']){
  for(const [budgetOA,detailOA]of [[missing,'OA001'],['OA001',missing],[missing,missing]]){
   const result=match([entry('供应商甲','甲公司',budgetOA)],{合同编号:detailOA});assert.equal(result.status,'review',JSON.stringify([budgetOA,detailOA]));assert.equal(result.method,'supplier-subject');
   assert.match(result.reason,/缺少有效OA号/);assert.equal(result.candidates.length,1);assert.equal(result.candidates[0].source.row,2);
  }
 }
});
test('同OA多个预算候选必须核对，不按名称或金额消歧，不合并金额',()=>{
 for(const rows of [[entry(),entry('供应商乙','乙公司','OA001',200)],[entry('供应商甲','甲公司','OA001',40),entry('供应商甲','甲公司','OA001',60)],[entry(),entry()]]){
  const result=match(rows);assert.equal(result.status,'review');assert.equal(result.candidates.length,2);assert.equal(result.method,'oa');assert.match(result.reason,/同一OA号.*多条预算/);
 }
});
test('无OA候选时名称主体多条也不以金额或仅一条缺号筛选',()=>{
 for(const codes of [['OA001','OA002'],['','OA002'],['','']]){
  const result=match([entry('供应商甲','甲公司',codes[0]),entry('供应商甲','甲公司',codes[1],200)],{合同编号:codes[0]==='OA001'?'':'OA003'});assert.equal(result.status,'review');assert.equal(result.candidates.length,2);assert.match(result.reason,/同一供应商及付款主体.*多条预算/);
 }
});
test('分批金额不等于整笔预算时核对，不按小于预算或累计相等通过',()=>{
 const budget=parse(book([entry('供应商甲','甲公司','OA001',100)]));
 for(const amount of [40,60,100.01]){const result=C.matchBudget(payment({本次申请付款金额:amount}),budget);assert.equal(result.status,'review');assert.match(result.reason,/申请金额.*预算金额.*不一致/);}
 assert.equal(C.matchBudget(payment(),budget).status,'matched');assert.equal(C.matchBudget(payment(),budget).status,'matched');assert.equal(budget.rows[0].amount,10000n);
});
test('金额零有效，非法申请金额必须核对',()=>{
 assert.equal(match([entry('供应商甲','甲公司','OA001',0)],{本次申请付款金额:0}).status,'matched');
 for(const amount of ['',null,'/',-1,'0.001']){const result=match([entry()],{本次申请付款金额:amount});assert.equal(result.status,'review');assert.match(result.reason,/申请金额异常/);}
});
test('空白或占位供应商与主体、包含多家供应商不能自动通过',()=>{
 for(const field of ['supplier','subject'])for(const value of ['', '/', '待核对', '多家供应商', '供应商甲、供应商乙']){
  const budget=parse(book([entry(field==='supplier'?value:'供应商甲',field==='subject'?value:'甲公司')]));assert.deepEqual(budget.errors,[]);
  assert.equal(C.matchBudget(payment(),budget).status,'review');
  const request=payment(field==='supplier'?{'供应商全称':value}:{'付款主体':value});assert.equal(C.matchBudget(request,budget).status,'review');
 }
});
test('多个或异常OA号不得猜测匹配，保留预算来源用于核对',()=>{
 for(const oa of ['OA001;OA002','OA001、OA002','OA001 OA002','MDST-DGFK20261201001\nMDST-DGFK20261201002','OA001/002','未知']){
  const budget=parse(book([entry('供应商甲','甲公司',oa)]));assert.deepEqual(budget.errors,[]);const result=C.matchBudget(payment({合同编号:''}),budget);assert.equal(result.status,'review',oa);assert.match(result.reason,/OA号.*多个编号或格式异常/);assert.equal(result.candidates[0].source.row,2);
  const request=match([entry()],{合同编号:oa});assert.equal(request.status,'review');assert.match(request.reason,/付款明细OA号/);
 }
});
test('未读到预算、无候选或预算错误不能返回已匹配',()=>{
 assert.equal(C.matchBudget(payment(),null).status,'review');assert.equal(C.matchBudget(payment(),{errors:['错误'],rows:[]}).status,'review');
 const result=match([entry('无关供应商','其他公司','OA002')]);assert.equal(result.status,'review');assert.equal(result.candidates.length,0);assert.match(result.reason,/未找到对应付款/);
});

function monthlyBook() {
 const b=book([entry('供应商乙','甲公司','OA001',200)],HEADERS,'2027年1月');
 X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['月份','12月','1月'],['预算',100,200]]),'汇总');
 X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([HEADERS,entry()]),'2026年12月');
 X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([HEADERS,entry('供应商丙','瑞朗德','',0)]),'2026年12月-瑞朗德');
 return b;
}
test('新版月份预算按年份排序，上传后必须选择月份，即使仅一个月也不自动使用',()=>{
 const b=monthlyBook(),result=parse(b);
 assert.deepEqual(result.months,[{value:'2026-12',label:'2026年12月',sheetNames:['2026年12月','2026年12月-瑞朗德']},{value:'2027-01',label:'2027年1月',sheetNames:['2027年1月']}]);
 assert.deepEqual(result.errors,['请选择预算月份']);assert.equal(result.rows.length,0);
 assert.deepEqual(parse(book([entry()],HEADERS,'2026年12月')).errors,['请选择预算月份']);
 assert.match(C.parseBudget(b,'预算.xlsx',X,'','2028-01').errors[0],/月份不存在/);
 assert.deepEqual(parse(b,'2026年12月').errors,['请选择预算月份'],'旧工作表缓存不能绕过月份选择');
});
test('选择月份同时读取普通与瑞朗德明细，跨月同OA不混入，保留来源、零金额及原文件',()=>{
 const b=monthlyBook(),before=JSON.stringify(b),dec=C.parseBudget(b,'预算.xlsx',X,'','2026-12');
 assert.deepEqual(dec.errors,[]);assert.equal(dec.month,'2026-12');assert.equal(dec.rows.length,2);
 assert.deepEqual(dec.rows.map(row=>[row.source.sheet,row.source.row,row.amount]),[['2026年12月',2,10000n],['2026年12月-瑞朗德',2,0n]]);
 assert.equal(C.matchBudget(payment(),dec).status,'matched');
 const jan=C.parseBudget(b,'预算.xlsx',X,'','2027-01');
 assert.equal(jan.rows.length,1);assert.equal(jan.rows[0].amount,20000n);
 assert.equal(C.matchBudget(payment(),jan).status,'review');assert.equal(JSON.stringify(b),before);
});
test('所选月份任一附表有金额或表头异常时整月阻断，其他月份异常不影响当前月',()=>{
 for(const amount of ['',-1,'1.0.1']){
  const b=monthlyBook();b.Sheets['2026年12月-瑞朗德'].D2={t:'s',v:amount};
  const dec=C.parseBudget(b,'预算.xlsx',X,'','2026-12');
  assert.equal(dec.rows.length,0);assert.match(dec.errors.join(' '),/2026年12月-瑞朗德!D2/);
  assert.deepEqual(C.parseBudget(b,'预算.xlsx',X,'','2027-01').errors,[]);
 }
 const b=monthlyBook();delete b.Sheets['2026年12月-瑞朗德'].D1;
 const result=C.parseBudget(b,'预算.xlsx',X,'','2026-12');
 assert.equal(result.rows.length,0);assert.match(result.errors.join(' '),/瑞朗德.*缺少预算表头/);
});
