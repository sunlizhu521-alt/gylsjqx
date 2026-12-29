const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-check-core.js');
const columnMap=headers=>Object.fromEntries(headers.map((name,i)=>[name,i]));
const SUM=columnMap(C.SUMMARY),DIFF=columnMap(C.DETAIL),ORDER=columnMap(C.ORDER_DETAIL);
const ph=['单据编号','OA备货流程号','事业部','运营','供应商','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭'];
const fh=['事业部','销售分渠道','运营','OA备货流程号','供应商简称','物料编码','采购订单号','未交付数量','已发货数量'];
function source(rows,kind,changes={}){
 const book=X.utils.book_new();
 if(kind==='po')X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([ph,...rows]),'Sheet1');
 else for(const person of ['徐英','操思敏','邢芳芳','李奇'])X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([fh,...(person==='徐英'?rows:[])]),person);
 return {book,filename:kind+'.xlsx',...changes};
}
const po=(id='CGDD1',q=5,s='甲有限公司',code='001',closed='未关闭',bizClosed='正常',division='国内事业部',owner='运营甲',orderQty=10,receivedQty=5,oa='MDST-WCBH20260101001')=>[id,oa,division,owner,s,code,orderQty,receivedQty,q,closed,bizClosed];
const fu=(id='CGDD1',q=5,s='甲',code='001',division='国内事业部',channel='国内事业部',owner='运营甲',shipped=5,oa='MDST-WCBH20260101001')=>[division,channel,owner,oa,s,code,id,q,shipped];
const build=(p,f,extra={})=>C.build({purchase:source(p,'po'),fulfillment:source(f,'f'),...extra});
const makeBook=(headers,rows,filename='维度.xlsx')=>{const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...rows]),'Sheet1');return {book,filename};};

const oaA='MDST-WCBH20260101001',oaB='MDST-WCBH20260101002';
const purchaseLine=(q,oa=oaA,received=0)=>po('CGDD1',q,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',q+received,received,oa);
const fulfillmentLine=(q,oa=oaA,id='CGDD1')=>fu(id,q,'甲','001','国内事业部','国内事业部','运营甲',0,oa);
const actions=result=>[...result.summary.map(r=>r[C.SUMMARY.indexOf('建议金蝶更新动作')]),...result.detail.map(r=>r[C.DETAIL.indexOf('调整金蝶建议')]),...result.orderDetail.map(r=>r[C.ORDER_DETAIL.indexOf('调整金蝶建议')])].join('\n');
const updateNewOrder=/回填新建的采购订单号/;

const divisionOne='海外事业一部',americas=divisionOne+'*美洲部',multi=divisionOne+'*多渠道部';
const channelPo=(code,q,received=0,group=divisionOne)=>po('CGDD013670',q,'甲有限公司',code,'未关闭','正常',group,'运营甲',q+received,received);
const channelFu=(code,q,group,owner='运营甲')=>fu('CGDD013670',q,'甲',code,divisionOne,group,owner,0);
test('按销售分渠道拆单，以履约行数最少为准，原行终止后再编变更行号',()=>{
 const p=[channelPo('001',11,8),channelPo('002',50),channelPo('001',11),channelPo('003',100),channelPo('003',140),channelPo('004',5),channelPo('005',10),channelPo('006',1)];
 const f=[channelFu('001',22,multi),channelFu('002',40,americas),channelFu('003',226,multi),channelFu('004',5,americas),channelFu('005',12,americas),channelFu('006',0,multi)];
 const b=build(p,f);
 const notices=b.summary.map(r=>r.at(-3)).filter(Boolean);
 assert.equal(notices.length,1);
 const note=notices[0];
 assert.match(note,/原单事业部.*海外事业一部.*销售分渠道.*美洲部/);
 assert.match(note,/多渠道部.*新建采购订单.*2行.*248件/);
 assert.doesNotMatch(note,/销售分渠道不一致|整单关闭/);
 assert.deepEqual([...note.matchAll(/采购订单内第(\d+)行/g)].map(m=>+m[1]),[1,3,4,5,8]);
 assert.deepEqual([...note.matchAll(/变更单第(\d+)行/g)].map(m=>+m[1]),[1,3]);
 assert.match(note,/已入库8.*行终止（剩余11→0）/);
 assert.match(note,/变更单第1行.*50→40/);
 assert.match(note,/变更单第3行.*10→12/);
 assert.equal(note.match(/新单第\d+行[^\n]*22件/g).length,1);
 assert.equal(note.match(/新单第\d+行[^\n]*226件/g).length,1);
 for(const [sheet,col] of [['summary',SUM.物料编码],['detail',DIFF.物料编码],['orderDetail',ORDER.物料编码]]){
  const moved=b[sheet].filter(r=>['001','003'].includes(r[col]));
  assert.equal(moved.length,sheet==='orderDetail'?4:2);
  assert.equal(moved.filter(row=>updateNewOrder.test(row.at(-2))).length,2);
  for(const row of moved){
   assert.doesNotMatch(row.at(-2),/删除采购订单号/);
   if(sheet!=='summary')assert.match(row.at(-3),/行终止.*多渠道部/);
   if(sheet==='orderDetail')assert.equal(row[ORDER.需调整差额],-row[ORDER.剩余入库数量]);
  }
 }
 assert.deepEqual(b.summary.find(r=>r[SUM.物料编码]==='003').slice(SUM.金蝶剩余入库数量,SUM.差额+1),[240,226,-14]);
 assert.equal(b.purchaseRows[0].receivedQty,8);
});

test('分渠道仅取有效需求，行数相同优先保留原单渠道，缺少渠道或数量矛盾时不盲拆',()=>{
 const p=['001','002','003'].map(code=>channelPo(code,5,0,americas));
 const f=[channelFu('001',5,multi),channelFu('002',5,americas),channelFu('003',0,multi)];
 assert.match(actions(build(p,f)),/原单事业部.*销售分渠道.*美洲部.*多渠道部.*新建采购订单/);
 const missing=[channelFu('001',5,'','运营乙'),...f.slice(1)];
 assert.doesNotMatch(actions(build(p,missing)),/原单事业部|回填新建/);
 const channels=makeBook(['运营','销售分渠道','事业部'],[['运营乙',multi,divisionOne]],'分渠道表.xlsx');
 assert.match(actions(build(p,missing,{channels})),/多渠道部.*新建采购订单.*5件/);
 const bad=p.map(r=>r.slice());bad[0][6]=3;
 assert.doesNotMatch(actions(build(bad,f)),/新建采购订单|行终止（剩余5→0）.*多渠道部/);
 assert.doesNotMatch(actions(build(p,[channelFu('001',0,multi),...f.slice(1)])),/原单事业部|新建采购订单/);
});

test('缺少渠道时明确提示来源，补齐后只在每笔需求首个在途行提醒回填，按原单顺序编新单行号',()=>{
 const p=[channelPo('002',0,1),channelPo('002',2),channelPo('001',5),channelPo('002',8),channelPo('003',1),channelPo('004',1),channelPo('005',1)];
 const f=[channelFu('001',5,multi),channelFu('002',9,multi),channelFu('003',1,americas),channelFu('004',1,americas),channelFu('005',1,'')];
 const incomplete=build(p,f);
 assert.equal(incomplete.canExport,false);
 assert.deepEqual(incomplete.channelChoices.map(x=>[x.sheet,x.row,x.code]),[['徐英',6,'005']]);
 assert.equal(incomplete.summary.length,0);
 f[4][1]=americas;
 const b=build(p,f),notice=b.summary.map(r=>r.at(-3)).join('');
 assert.match(notice,/采购订单内第2行.*新单第1行 9件/);
 assert.match(notice,/采购订单内第3行.*新单第2行 5件/);
 const lines=b.orderDetail.filter(row=>row[ORDER.物料编码]==='002');
 assert.deepEqual(lines.map(row=>updateNewOrder.test(row.at(-2))),[false,true,false]);
 assert.equal(lines[0].at(-3),'');
});

test('同组多张采购单逐单列出双方 OA，金蝶订单明细只显示本单',()=>{
 const a='MDST-WCBH20260306001',b='MDST-WCBH20260312003',ids=['CGDD010810','CGDD014505'];
 const codes=['1002030084','1002030096','1002030113','1002040038'],p=[],f=[];
 for(const code of codes.slice().reverse()){
  const orders=code===codes[2]?ids.slice(0,1):ids;
  for(const id of orders)p.push(po(id,10,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',10,0,oaA));
  f.push(fu(orders.join('+'),orders.length*10,'甲',code,'国内事业部','国内事业部','运营甲',0,code===codes[1]?b+'+'+a:a+'+'+b));
 }
 const out=build(p,f);
 for(const [sheet,col] of [['summary',SUM.物料编码],['detail',DIFF.物料编码],['orderDetail',ORDER.物料编码]]){
  const rows=out[sheet];
  assert.equal(rows.length,sheet==='orderDetail'?7:4);
  assert.equal(rows[0][col],codes[0]);
  for(const row of rows){
   assert.equal(row[0],'OA号不一致');
   const affected=sheet==='orderDetail'?[row[ORDER.单据编号]]:row[col]===codes[2]?ids.slice(0,1):ids;
   for(const action of row.slice(-3,-1)){
    assert.equal(action.split('采购订单号：').length-1,affected.length);
    for(const id of affected)assert.ok(action.includes('采购订单号：'+id+'，金蝶OA号：'+oaA+'，履约表OA号：'+a+'、'+b),action);
    assert.doesNotMatch(action,/多出|与物料编码/);
   }
   assert.ok(row.at(-2).includes(row[col]));
  }
 }
});

test('不同采购单即使 OA 组合相同也要明确各自单号，保留各物料数量调整并跳过结案行',()=>{
 const p=[],f=[];
 for(const [code,qty,supplier,oa] of [['001',0,'甲',oaA],['002',9,'甲',oaA],['003',9,'甲',oaA],['004',9,'乙',oaA],['005',9,'甲','MDST-WCBH20260101003']]){
  const id='CGDD'+code;
  p.push(po(id,qty?10:0,supplier+'有限公司',code,'未关闭','正常','国内事业部','运营甲',10,qty?0:10,oa));
  f.push(fu(id,qty,supplier,code,'国内事业部','国内事业部','运营甲',0,oaB));
 }
 const out=build(p,f);
 for(const [sheet,col] of [['summary',SUM.物料编码],['detail',DIFF.物料编码],['orderDetail',ORDER.物料编码]]){
  assert.equal(out[sheet].length,4);
  for(const row of out[sheet]){
   assert.equal(row[0],'数量差异');
   assert.ok(row.at(-3).includes('采购订单号：CGDD'+row[col]+'，金蝶OA号：'+(row[col]==='005'?'MDST-WCBH20260101003':oaA)+'，履约表OA号：'+oaB));
   assert.doesNotMatch(row.at(-3),/多出|与物料编码/);
  }
 }
});

test('同一履约 OA 关联三张单，总量相等时命中任一 OA，三张表均不要求校准',()=>{
 const third='MDST-WCBH20260101003',p=[purchaseLine(5,oaA+'+MDST-WCBH20260101004'),purchaseLine(3,oaB),purchaseLine(2,third)];
 p[1][0]='CGDD2';p[2][0]='CGDD3';
 const out=build(p,[fulfillmentLine(10,oaA,'CGDD1+CGDD2+CGDD3')]);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,10,0]);
 assert.deepEqual(out.orderDetail.map(r=>r[ORDER.单据编号]).sort(),['CGDD1','CGDD2','CGDD3']);
 for(const row of [...out.summary,...out.detail,...out.orderDetail]){
  assert.equal(row[0],'一致');
  assert.deepEqual(row.slice(-3,-1),['','']);
 }
});

test('汇总中 CGDD014216 只改数量，OA 校准明确指向 CGDD013037',()=>{
 const oa='MDST-GYLTB20261117258',old='MDST-WCBH20260415005';
 const p=[purchaseLine(30,oa),purchaseLine(11,old)];p[0][0]='CGDD014216';p[1][0]='CGDD013037';
 const out=build(p,[fulfillmentLine(4,oa,p[0][0]),fulfillmentLine(11,oa,p[1][0])]);
 assert.equal(out.summary.length,1);
 const note=out.summary[0].at(-3);
 assert.match(note,/CGDD014216[\s\S]*30改为4/);
 assert.ok(note.includes('采购订单号：CGDD013037，金蝶OA号：'+old+'，履约表OA号：'+oa),note);
 assert.doesNotMatch(note,/多出|采购订单号：CGDD014216/);
});

test('伊康 CGDD011762 与已填同 OA 的另一单合计等量，不重复提醒补号',()=>{
 const ids=['CGDD011762','CGDD014570'],oa='MDST-WCBH20260507002',p=[],f=[];
 for(const code of ['1002050056','1002030158']){
  for(const [i,id] of ids.entries())p.push(po(id,5,'伊康有限公司',code,'未关闭','正常','国内事业部','甲',5,0,i?oa:'无'));
  f.push(fu(ids.join('+'),10,'伊康',code,'国内事业部','国内事业部','甲',0,oa));
 }
 const out=build(p,f);
 for(const [sheet,col] of [['summary',SUM.物料编码],['detail',DIFF.物料编码],['orderDetail',ORDER.物料编码]]){
  const rows=out[sheet].filter(r=>sheet!=='orderDetail'||r[ORDER.单据编号]===ids[0]);
  assert.deepEqual(rows.map(r=>r[col]),sheet==='detail'?[]:['1002030158','1002050056']);
  assert.ok(rows.every(r=>r[0]==='一致'&&r.at(-3)===''));
 }
 assert.ok(out.orderDetail.filter(r=>r[ORDER.单据编号]===ids[1]).every(r=>!r.at(-3)));
});

test('缺 OA 补号提示按供应商、缺号采购单和履约 OA 隔离，空白来源和其他核对内容保留',()=>{
 const p=[],f=[];
 for(const [code,id,oa,supplier] of [['001','CGDD1',oaA,'甲'],['002','CGDD1',oaA,'甲'],['003','CGDD1',oaB,'甲'],['004','CGDD2',oaA,'甲'],['005','CGDD1',oaA,'乙'],['006','CGDD1','','甲'],['007','CGDD1','','甲']]){
  p.push(po(id,5,supplier+'有限公司',code,'未关闭','正常','国内事业部','甲',5,0,''));
  f.push(fu(id,5,supplier,code,'国内事业部',code==='002'?'其他渠道':'国内事业部','甲',0,oa));
 }
 const out=build(p,f);
 for(const [sheet,col] of [['summary',SUM.物料编码],['detail',DIFF.物料编码],['orderDetail',ORDER.物料编码]]){
  const note=code=>out[sheet].find(row=>row[col]===code).at(-3);
  const [first,other]=sheet==='summary'?['002','001']:['001','002'];
  assert.match(note('002'),/销售分渠道不一致/);
  assert.ok(note(other).includes('与物料编码'+first+'同时调整'));
  for(const code of [first,'003','004','005'])assert.match(note(code),/金蝶缺OA号.*履约运营OA/);
  for(const code of ['006','007']){
   if(sheet==='detail')assert.ok(!out.detail.some(row=>row[col]===code));
   else assert.equal(note(code),'');
  }
 }
});

test('郎成两单缺 OA：汇总和差异明细列出两单，订单明细只提示本单，不推断 OA 对应顺序',()=>{
 const ids=['CGDD010177','CGDD010180'],oa='MDST-WCBH20251103001＋MDST-WCBH20251212003';
 const order=(id,q)=>po(id,q,'郎成有限公司','1015010097','未关闭','正常','国内事业部','甲',q,0,'');
 const rows=[fu(ids.slice().reverse().join('+'),35,'郎成','1015010097','国内事业部','国内事业部','甲',0,oa)];
 const out=build([order(ids[1],20),order(ids[0],10),order(ids[0],5)],rows);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[35,35,0]);
 const expected=label=>'1. 金蝶补充信息：金蝶缺OA号（采购订单号：'+label+'，履约运营OA：'+oa+'，请逐单核实对应关系后补填）';
 for(const sheet of [out.summary,out.detail])assert.equal(sheet[0].at(-3),expected(ids.join('、')));
 assert.equal(out.orderDetail.length,3);
 for(const id of ids)assert.deepEqual(out.orderDetail.filter(r=>r[ORDER.单据编号]===id).map(r=>r.at(-3)).filter(Boolean),[expected(id)]);
});

test('金蝶缺 OA 只列实际匹配的单号，履约表多填的未找到单号保留独立提醒',()=>{
 const out=build([purchaseLine(5,'')],[fulfillmentLine(5,oaA,'CGDD1+CGDD404')]);
 for(const sheet of [out.summary,out.detail,out.orderDetail]){
  const first=sheet[0].at(-3).split('\n')[0];
  assert.match(first,/采购订单号：CGDD1，履约运营OA：MDST-WCBH20260101001/);
  assert.doesNotMatch(first,/CGDD404/);
 }
 assert.match(out.summary[0].at(-3),/金蝶未查到采购订单号：CGDD404/);
});

test('瑞朗德：原单缺物料，履约栏核对可用候选，无可用余量才建议新建并清空单号',()=>{
 const order=(id,code,q,closed='未关闭')=>po(id,q,'瑞朗德有限公司',code,closed,'正常','国内事业部','王志豪',q,0,oaA);
 const p=[order('CGDD014497','1007010350',120),order('CGDD013508','1007010341',300)];
 const f=[];
 for(const [code,q] of [['1007010332',141],['1007010333',252],['1007010334',254],['1007010621',600],['1007010622',400],['1007010623',600]]){
  const candidate=code.startsWith('10070103');
  if(candidate)p.push(order('CGDD009507',code,150));
  f.push(fu(candidate?'CGDD014497':'CGDD013508',q,'瑞朗德',code,'国内事业部','国内事业部','王志豪',0,''));
 }
 p.push(po('CGDD010961',0,'瑞朗德有限公司','1007010621','已关闭','业务关闭','国内事业部','王志豪',100,100,oaA));
 const out=build(p,f);
 for(const [sheet,c,id] of [['summary',SUM.物料编码,SUM.金蝶订单号],['detail',DIFF.物料编码,DIFF.金蝶订单号]]){
  const items=out[sheet].filter(r=>r[sheet==='summary'?SUM.履约未交付数量:DIFF.履约未交付数量]>0);
  assert.equal(items.length,6);
  for(const r of items){
   const note=r.at(-3);
   assert.match(r.at(-2),/核实采购订单号和物料编码/);
   assert.doesNotMatch(note,/无金蝶单号|建议补下/);
   if(r[c].startsWith('10070103')){
    assert.match(note,/CGDD014497.*无需终止.*核实采购主体/);
    assert.match(r.at(-2),/CGDD009507.*剩余入库数量150/);
   }else{
    assert.equal(r[id],'');
    assert.doesNotMatch(note,/CGDD010961/);
    assert.ok(note.includes('新建采购订单数量'+(r[c]==='1007010622'?400:600)));
    assert.match(r.at(-2),updateNewOrder);
    assert.match(note,/CGDD013508.*无需终止/);
    assert.match(r.at(-2),/CGDD013508/);
   }
  }
 }
 const balance=out.orderDetail.filter(r=>r[ORDER.单据编号]==='CGDD009507');
 assert.equal(balance.length,3);
 for(const r of balance){
  assert.equal(r[ORDER.有效未交付数量],150);
  assert.match(r.at(-3),/核实/);
  assert.doesNotMatch(r.at(-3),/行终止|变更单|调整到0/);
 }
 assert.equal(out.fulfillmentRows.filter(r=>r.rawOrder==='CGDD013508').length,3);
});

test('CGDD014497 缺物料按履约原事业部新建，无需再终止原单，花名册不能覆盖',()=>{
 const id='CGDD014497',code='1007010332';
 const roster=makeBook(['姓名','一级部门'],[['王志豪','国内事业部']]);
 const rows=Array.from({length:26},(_,i)=>[
  ...po(id,10,'瑞朗德有限公司',String(1007010400+i),'已关闭','正常','国内事业部','王志豪',10,0,''),
  i===0||i===7||i>=14?'业务终止':'正常'
 ]);
 const demand=fu(id,141,'瑞朗德',code,'海外事业一部','','王志豪',0,'');
 for(const refs of [{},{roster}]){
  const r=build([],[demand],{purchase:makeBook([...ph,'业务终止'],rows),...refs});
  for(const [row,division,order] of [[r.summary[0],SUM.事业部,SUM.金蝶订单号],[r.detail[0],DIFF.事业部,DIFF.金蝶订单号]]){
   assert.equal(row[division],'海外事业一部');
   assert.notEqual(row[division+1],'国内事业部');
   assert.equal(row[order],'');
   assert.match(row.at(-3),/CGDD014497.*无需终止/);
   assert.doesNotMatch(row.at(-3),/国内事业部|事业部不同|不抵扣|1、8、15–26/);
   assert.match(row.at(-3),/海外事业一部新建采购订单数量141件/);
   assert.match(row.at(-3),/事业部：海外事业一部｜销售分渠道：海外事业一部\*多渠道部｜运营：王志豪/);
   assert.match(row.at(-2),/回填新建的采购订单号.*CGDD014497/);
   assert.doesNotMatch(row.at(-3),/建议订单重启|下推金蝶变更单/);
  }
  assert.equal(r.orderDetail.length,0);
  assert.equal(r.fulfillmentRows[0].rawOrder,id);
 }
});

test('缺物料时即使同 OA、同供应商、等量也不能借用其他事业部的订单，保留同部候选',()=>{
 const id='CGDD1',other='CGDD2',same='CGDD3';
 const order=(no,code,div,qty)=>po(no,qty,'甲有限公司',code,'未关闭','正常',div,'甲',qty,0,oaA);
 const p=[order(id,'009','国内事业部',10),order(other,'001','国内事业部',141)];
 const roster=makeBook(['姓名','一级部门'],[['甲','国内事业部']]);
 for(const oa of ['',oaA]){
  const f=[fu(id,141,'甲','001','海外事业一部','海外事业一部*多渠道部','甲',0,oa)];
  const r=build(p,f,{roster}),need=r.summary.find(row=>row[SUM.履约未交付数量]===141);
  assert.equal(need[SUM.事业部],'海外事业一部');
  assert.equal(need[SUM.金蝶剩余入库数量],null);
  assert.doesNotMatch(need.slice(-3,-1).join(),/CGDD2|国内事业部|不抵扣|事业部不同/);
  assert.match(need.at(-3),/新建采购订单数量141件/);
  assert.doesNotMatch(need.at(-2),/修正为|改为CGDD2/);
  const mixed=build([...p,order(same,'001','海外事业一部',141)],f,{roster});
  const hit=mixed.detail.find(row=>row[DIFF.履约未交付数量]===141);
  assert.doesNotMatch(hit.at(-3),/新建采购订单/);
  assert.match(hit.slice(-3,-1).join(' '),/CGDD3/);
  if(oa)assert.equal(hit[DIFF.金蝶剩余入库数量],141);
 }
});

test('缺物料或原单未导出时，花名册映射重合也不能把异部采购量并回汇总',()=>{
 const roster=makeBook(['姓名','一级部门'],[['甲','国内事业部'],['乙','海外事业一部']]);
 const other=po('CGDD2',6,'甲有限公司','001','未关闭','正常','国内事业部','乙',6,0,oaA);
 const f=fu('CGDD1',6,'甲','001','海外事业一部',americas,'甲',0,oaA);
 for(const rows of [[other],[other,po('CGDD1',5,'甲有限公司','009')]]){
  const out=build(rows,[f],{roster});
  const need=out.summary.find(r=>r[SUM.履约未交付数量]===6);
  assert.equal(need[0],'数量差异');
  assert.equal(need[SUM.金蝶订单号],'');
  assert.equal(need[SUM.金蝶剩余入库数量],null);
  assert.match(need.at(-3),/CGDD1[\s\S]*新建采购订单数量6件/);
  assert.doesNotMatch(need.at(-2),/CGDD2/);
 }
});

test('另找采购单用原表事业部，同部未结余量可核实，异部已关闭原单不能重启，直接匹配时分别列示原渠道与目标渠道',()=>{
 const roster=makeBook(['姓名','一级部门'],[['甲','海外事业二部'],['乙','国内事业部']]);
 const old=po('CGDD1',6,'甲有限公司','001','已关闭','正常','海外事业二部','甲',10,4,oaA);
 const other=po('CGDD2',6,'甲有限公司','001','未关闭','正常','国内事业部','乙',6,0,oaA);
 const f=fu('CGDD1',6,'甲','001','国内事业部','国内事业部','甲',0,oaA);
 const check=build([old,other],[f],{roster});
 assert.match(actions(check),/核实金蝶采购单号CGDD2/);
 assert.doesNotMatch(actions(check),/重启|终止|新建采购订单|整单关闭/);
 const create=build([old],[f],{roster});
 assert.match(actions(create),/CGDD1.*无需终止.*国内事业部.*新建采购订单数量6件/);
 assert.doesNotMatch(actions(create),/建议订单重启/);
 old[9]='未关闭';
 const direct=build([old],[f],{roster});
 assert.equal(direct.summary.length,2);
 const summaryByDivision=name=>direct.summary.find(r=>r[SUM.事业部]===name).slice(SUM.金蝶剩余入库数量,SUM.差额+1);
 assert.deepEqual(summaryByDivision('海外事业二部'),[6,null,-6]);
 assert.deepEqual(summaryByDivision('国内事业部'),[null,6,6]);
 assert.match(actions(direct),/CGDD1.*调整至国内事业部.*6件/);
 assert.doesNotMatch(actions(direct),/新建采购订单/);
});

test('缺物料候选按同供应商和单号汇总，过滤已分配、异供应商及已关闭数量',()=>{
 const other=(id,q,s='甲有限公司',closed='未关闭')=>po(id,q,s,'001',closed,'正常','国内事业部','运营甲',q,0,oaB);
 const out=build([po('CGDD1',5,'甲有限公司','009'),other('CGDD2',3),other('CGDD2',7),other('CGDD3',6),
  other('CGDD2',50,'甲有限公司','已关闭'),other('CGDD4',10,'乙有限公司')],
  [fulfillmentLine(10,'','CGDD1'),fulfillmentLine(6,oaB,'CGDD3')]);
 const r=out.detail.find(r=>r[1]==='仅履约');
 assert.match(r.at(-2),/CGDD2.*剩余入库数量10/);
 assert.match(r.at(-3),/核实采购主体/);
 assert.doesNotMatch(r.slice(-3,-1).join(),/CGDD3|CGDD4|新建采购订单|剩余入库数量60/);
 assert.equal(r[DIFF.金蝶剩余入库数量],null);
 assert.equal(out.records.find(r=>r.poIds.includes('CGDD3')).status,'一致');
 assert.equal(out.records.find(r=>r.poIds.includes('CGDD4')).planKind,'仅采购');
});

test('CGDD010842 缺少 1007010012，排除异部和已足额对应订单，按两个 OA 新建 80 件及 6 件，无需终止其他物料',()=>{
 const old='CGDD010842',code='1007010012',other='CGDD012969',a='MDST-WCBH20260109014',b='MDST-WCBH20251113009';
 const demand=(id,n,oa,material=code)=>fu(id,n,'甲',material,divisionOne,americas,'运营甲',0,oa);
 const order=(id,n,d=americas,material=code)=>[...po(id,n,'甲有限公司',material,'未关闭','正常',d,'运营甲',n,0,oaA),'国源'];
 const orders=[order(old,8,divisionOne,'009'),order(other,150),order('CGDD013619',20,'海外事业二部')];
 const fulfillment=[demand(old,8,oaA,'009'),demand(old,50,a),demand(old,30,a),demand(old,6,b),demand(other,150,oaA)];
 const out=build([],fulfillment,{purchase:makeBook([...ph,'采购组织'],orders)});
 const total=out.summary.find(r=>r[SUM.物料编码]===code&&r[SUM.事业部]===divisionOne);
 assert.deepEqual(total.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[150,236,86]);
 const needs=out.detail.filter(r=>r[DIFF.物料编码]===code&&[80,6].includes(r[DIFF.履约未交付数量]));
 assert.equal(needs.length,2);
 for(const row of needs){
  assert.equal(row[DIFF.金蝶订单号],'');
  assert.match(row.at(-3),/CGDD010842.*新建采购订单数量.*采购主体：国源/);
  assert.ok(row.at(-3).includes('数量'+row[DIFF.履约未交付数量]+'件'));
  assert.match(row.at(-2),updateNewOrder);
  assert.doesNotMatch(row.slice(-3,-1).join(),/CGDD013619|CGDD012969|已关联|不抵扣|事业部不同|整单关闭/);
 }
 assert.match(total.at(-2),/徐英第3行.*50件[\s\S]*徐英第4行.*30件[\s\S]*徐英第5行.*6件/);
 assert.equal(out.orderDetail.find(r=>r[ORDER.单据编号]===old).at(-3),'');
 assert.equal(out.orderDetail.find(r=>r[ORDER.单据编号]===other).at(-3),'');
 // 原单缺物料且同部门有尚未核清的余量，不能直接新建。
 for(const [n,oa] of [[100,oaA],[null,oaA],[100,oaB],[null,oaB]]){
  const partial=build(orders.slice(0,2),[...fulfillment.slice(0,2),demand(other,n,oa)]);
  const need=partial.detail.find(r=>r[DIFF.履约未交付数量]===50);
  assert.match(need.at(-3),/核实/);
  assert.doesNotMatch(need.at(-3),/新建采购订单|整单关闭/);
 }
});

const buildSameSubject=(p,f,extra={})=>build([],f,{...extra,purchase:makeBook([...ph,'采购组织'],p.map(row=>[...row,'主体甲']))});

test('CGDD010838：原单先占70件，缺料三行只使用另单100件一次，按净缺口新建164件',()=>{
 const third='MDST-WCBH20251212020',latest='CGDD016585',old='CGDD010839';
 const orders=[...['CGDD1','CGDD010838','CGDD3'].map(id=>po(id,1,'甲有限公司','009')),
  purchaseLine(100,oaB).with(0,old),purchaseLine(70,oaB).with(0,latest)];
 const purchase=makeBook([...ph,'采购组织','采购日期'],orders.map(p=>[...p,'主体甲',p[0]===latest?'2026/12/28':'2026/03/17']));
 const demands=[fulfillmentLine(79,oaA),fulfillmentLine(100,third,'CGDD010838'),fulfillmentLine(85,oaA,'CGDD3'),fulfillmentLine(70,oaB,latest)];
 for(const entries of [demands,[...demands].reverse()]){
  const out=build([],entries,{purchase});
  assertNetNew(out,164);
  const notes=fulfillmentNotes(out);
  assert.match(notes,/CGDD010838.*CGDD010839.*抵扣100件/);
  assert.doesNotMatch(notes,/追加采购订单号\s*CGDD016585/);
  const rows=out.summary.filter(r=>r[SUM.物料编码]==='001');
  assert.equal(rows.reduce((n,r)=>n+r[SUM.履约未交付数量],0),334);
  assert.equal(rows.reduce((n,r)=>n+r[SUM.金蝶剩余入库数量],0),170);
 }
});

function fulfillmentNotes(out){
 return out.detail.map(r=>r[DIFF.建议履约表动作]).join('\n');
}

// 核实实际新建数量和对应的原始采购行，采购单只有借出余量时不得发生变更。
function assertNetNew(out,qty,code='001'){
 assert.equal(out.canExport,true);
 const notes=out.summary.filter(r=>r[SUM.物料编码]===code).map(r=>r.at(-3)).join('\n');
 const amounts=[...notes.matchAll(/新建采购订单(?:数量|（[^）\n]*共)\s*(\d+)/g)].map(m=>+m[1]);
 assert.equal(amounts.reduce((n,q)=>n+q,0),qty,notes);
 if(qty)assert.match(fulfillmentNotes(out),/回填|填入新/);
 else assert.doesNotMatch(notes,/新建采购订单/);
 assert.doesNotMatch(actions(out),/暂缓新建|跨订单追加|选一张|重叠，请明确|在途数量备注|余量归属待核实/);
 for(const row of out.orderDetail.filter(r=>r[ORDER.物料编码]===code)){
  if(row[ORDER.有效未交付数量]>0)assert.equal(row[ORDER.需调整差额]||0,0,row.at(-3));
  assert.doesNotMatch(row.at(-3),/调增|行终止|下推金蝶变更单|整单关闭/);
 }
}

test('同单多OA共用80件，另外70和5只在原单调增75件',()=>{
 const f=[fulfillmentLine(70,oaB),fulfillmentLine(5,'MDST-WCBH20251016006'),fulfillmentLine(80,oaA)];
 const out=buildSameSubject([purchaseLine(80)],f);
 assert.equal(out.orderDetail.length,1);
 assert.equal(out.orderDetail[0][ORDER.需调整差额],75);
 assert.match(actions(out),/变更单第1行.*80(?:→|调整到|改为)155/);
 assert.doesNotMatch(actions(out),/重叠|新建采购订单|暂缓新建/);
 for(const oa of f.map(a=>a[3]))assert.ok(out.summary.some(r=>r[SUM.OA备货流程号].includes(oa)));
});

test('同主体先扣除原单已匹配的需求，只借净余量，原单缺物料时新建不足部分',()=>{
 const p=[purchaseLine(20),po('CGDD2',1,'甲有限公司','009')];
 for(const qty of [10,16]){
  const out=buildSameSubject(p,[fulfillmentLine(10,oaB),fulfillmentLine(qty,oaA,'CGDD2')]);
  assertNetNew(out,qty-10);
  assert.match(fulfillmentNotes(out),/CGDD1.*抵扣10件/);
  assert.doesNotMatch(actions(out),/20(?:→|调整到)26/);
 }
});

test('同物料原单仍在途的缺口在本单调增，另一已入完的订单按自身缺口新建',()=>{
 const p=[purchaseLine(110,oaA,10),purchaseLine(0,oaB,70).with(0,'CGDD2')];
 const out=buildSameSubject(p,[fulfillmentLine(120,oaA),fulfillmentLine(70,oaB,'CGDD2')]);
 const line=out.orderDetail.find(r=>r[ORDER.单据编号]==='CGDD1');
 assert.equal(line[ORDER.累计入库数量],10);
 assert.equal(line[ORDER.需调整差额],10);
 assert.match(line.at(-3),/120(?:→|调整到|改为)130/);
 assert.match(actions(out),/新建采购订单(?:数量|（[^）\n]*共)70(?!\d)/);
 assert.doesNotMatch(actions(out),/120(?:→|调整到)200|跨订单追加/);
});

test('原单缺物料时，其他订单已经匹配的150件即使 OA 不同也不能重复使用',()=>{
 const p=[po('CGDD1',8,'甲有限公司','009'),purchaseLine(150,oaA).with(0,'CGDD2')];
 const f=[fulfillmentLine(50,'MDST-WCBH20260101003'),fulfillmentLine(150,oaB,'CGDD2')];
 const out=buildSameSubject(p,f);
 assertNetNew(out,50);
 assert.match(actions(out),/CGDD2.*金蝶OA号.*履约表OA号/);
 const withFree=buildSameSubject([...p,purchaseLine(10,oaA).with(0,'CGDD3')],f);
 assertNetNew(withFree,40);
 assert.match(fulfillmentNotes(withFree),/CGDD3.*抵扣10件/);
 assert.doesNotMatch(fulfillmentNotes(withFree),/追加采购订单号\s*CGDD2/);
});

test('CGDD010839：原单无此物料时只新建缺口；已有139件时在李奇第228行补填69件',()=>{
 const code='1007010114',oa='MDST-WCBH20251017001',id='CGDD010839';
 const old=['CGDD009937','CGDD009958'].map(no=>po(no,0,'甲有限公司','1007010113','已关闭','正常',americas,'运营甲',10,10,oa));
 const order=po(id,70,'甲有限公司',code,'未关闭','正常',americas,'赵恬幸',70,'',oaA+'+'+oaB);
 const demand=(no,n)=>fu(no,n,'甲',code,divisionOne,americas,'李佳艳',0,oa);
 const others=['另1','另2'].map(c=>po(id,5,'甲有限公司',c,'未关闭','正常',americas,'赵恬幸'));
 const fulfillment=source([],'f');
 X.utils.sheet_add_aoa(fulfillment.book.Sheets.李奇,[
  demand(id,70),demand('CGDD009958+CGDD009937',69),
  demand('CGDD010838',25).with(3,oaB),...others.map(p=>demand(id,5).with(5,p[5]).with(3,oaA))
 ],{origin:'A227'});
 const other=po('CGDD010838',25,'甲有限公司',code,'未关闭','正常',americas,'李佳艳',25,0,oaB);
 for(const qty of [70,139]){
  const host=order.with(6,qty).with(8,qty);
  const out=buildSameSubject([...old,...others,host,other],[],{fulfillment});
  assertNetNew(out,139-qty,code);
  const rows=out.summary.filter(r=>r[SUM.物料编码]===code);
  assert.equal(rows.reduce((n,r)=>n+r[SUM.金蝶剩余入库数量],0),qty+25);
  assert.equal(rows.reduce((n,r)=>n+r[SUM.履约未交付数量],0),164);
  const notes=fulfillmentNotes(out);
  if(qty===139){
   assert.match(notes,/李奇第228行.*追加采购订单号\s*CGDD010839.*抵扣69件/);
   assert.doesNotMatch(actions(out),/OA校准|行终止|整单关闭/);
  }else{
   assert.match(notes,/李奇第228行/);
   assert.doesNotMatch(notes,/追加采购订单号\s*CGDD010839/);
   assert.match(actions(out),/李奇第228行.*69件/);
  }
  assert.equal(fulfillment.book.Sheets.李奇.G228.v,'CGDD009958+CGDD009937');
 }
});

test('CGDD016585：原单需820件，余12件只可为同主体的李奇第220行抵扣',()=>{
 const id='CGDD016585',old='CGDD010842',code='1007010075',oa='MDST-WCBH20260514010',extra='MDST-WCBH20250911009';
 const purchase=[po(id,820,'甲有限公司',code,'未关闭','正常',americas,'赵恬幸',820,0,oa),po(old,5,'甲有限公司','009')];
 const fulfillment=source([],'f');
 const sheet=fulfillment.book.Sheets.李奇;
 X.utils.sheet_add_aoa(sheet,[fu(old,12,'甲',code,divisionOne,americas,'薛文乐',0,extra)],{origin:'A220'});
 X.utils.sheet_add_aoa(sheet,[fu(id,820,'甲',code,divisionOne,americas,'赵恬幸',0,oa)],{origin:'A403'});
 const org='浙江迈德斯特医疗器械科技有限公司',other='杭州国源养老科技有限公司';
 for(const original of [org,other]){
  const out=build([],[],{fulfillment,purchase:makeBook([...ph,'采购组织'],[
   [...purchase[0].with(6,832).with(8,832),org],[...purchase[1],original]
  ])});
  const notes=fulfillmentNotes(out);
  if(original===org){
   assertNetNew(out,0,code);
   assert.match(notes,/李奇第220行.*CGDD016585.*抵扣12件/);
   assert.doesNotMatch(actions(out),/运营不一致/);
  }else{
   assert.match(actions(out),/新建采购订单数量12(?!\d)/);
   assert.match(actions(out),/采购主体：杭州国源养老科技有限公司/);
   assert.match(actions(out),/李奇第220行.*12件/);
   assert.doesNotMatch(notes,/追加采购订单号\s*CGDD016585/);
  }
  assert.equal(sheet.G220.v,old);
 }
});

test('多名运营同一新建需求逐行列出数量，忽略零需求',()=>{
 const p=[purchaseLine(30),po('CGDD2',5,'甲有限公司','009')];
 const add=(q,owner)=>fulfillmentLine(q,oaB,'CGDD2').with(2,owner);
 const out=buildSameSubject(p,[fulfillmentLine(30),add(5,'运营乙'),add(7,'运营丙'),add(0,'运营丁')]);
 assertNetNew(out,12);
 const note=out.summary.map(r=>r.at(-3)).join('\n');
 assert.match(note,/徐英第3行.*5件.*运营乙/);
 assert.match(note,/徐英第4行.*7件.*运营丙/);
 assert.doesNotMatch(note,/运营不一致|运营丁|徐英第5行/);
});

test('同单多行调增用原单最后一条在途行，保留已入库数量，每笔需求只计一次',()=>{
 const p=[purchaseLine(30,oaA),purchaseLine(40,oaB,5)];
 const f=[fulfillmentLine(70,'MDST-WCBH20260101003'),fulfillmentLine(5,oaA),fulfillmentLine(7,oaB)];
 const out=buildSameSubject(p,f);
 const rows=out.orderDetail.filter(r=>r[ORDER.物料编码]==='001');
 assert.deepEqual(rows.map(r=>r[ORDER.需调整差额]||0),[0,12]);
 assert.equal(rows[1][ORDER.累计入库数量],5);
 assert.match(rows[1].at(-3),/变更单第2行.*45(?:→|调整到|改为)57/);
 assert.equal(out.summary.map(r=>r.at(-3)).join().match(/45(?:→|调整到|改为)57/g).length,1);
 assert.doesNotMatch(actions(out),/新建采购订单|跨订单追加/);
});

test('其他销售分渠道的在途数量不能抵扣或调增',()=>{
 const p=[channelPo('001',30,0,americas),channelPo('009',5).with(0,'CGDD2'),channelPo('001',8,0,multi).with(0,'CGDD3')];
 const f=[channelFu('001',30,americas),channelFu('001',5,americas).with(6,'CGDD2')];
 const out=buildSameSubject(p,f);
 assertNetNew(out,5);
 assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD3/);
 const other=buildSameSubject(p.slice(0,2),[f[0],f[1].with(1,multi)]);
 assertNetNew(other,5);
 assert.doesNotMatch(actions(other),/30(?:→|调整到)35/);
});

test('多笔缺料共用一条OA回退候选，余量不重复使用，原始行不改写',()=>{
 const orders=[purchaseLine(10),...['CGDD2','CGDD3'].map(id=>po(id,1,'甲有限公司','009'))];
 const out=buildSameSubject(orders,[fulfillmentLine(8,oaA,'CGDD2'),fulfillmentLine(7,oaA,'CGDD3')]);
 const matches=out.orderDetail.filter(row=>row[ORDER.单据编号]==='CGDD1');
 assert.equal(matches.length,1);
 assertNetNew(out,5);
 assert.deepEqual(out.fulfillmentRows.map(f=>f.qty),[8,7]);
 assert.deepEqual(out.fulfillmentRows.map(f=>f.rawOrder),['CGDD2','CGDD3']);
 assert.equal(out.records.reduce((n,r)=>n+r.fqty,0),15);
 assert.equal(out.records.reduce((n,r)=>n+(r.code==='001'?r.pqty:0),0),10);
});

test('同OA余量只覆盖一部分时先用另一单的可用量，不同时终止和调增',()=>{
 const orders=[purchaseLine(5),po('CGDD2',1,'甲有限公司','009'),purchaseLine(5,oaB).with(0,'CGDD3')];
 const result=buildSameSubject(orders,[fulfillmentLine(10,oaA,'CGDD2')]);
 const rows=result.orderDetail.filter(r=>r[ORDER.物料编码]==='001');
 assert.equal(rows.length,2);
 assertNetNew(result,0);
 assert.equal(rows.reduce((n,r)=>n+r[ORDER.有效未交付数量],0),10);
 const notes=fulfillmentNotes(result);
 for(const id of ['CGDD1','CGDD3'])assert.match(notes,new RegExp(id+'.*抵扣5件'));
});

test('原单已入库，另一张订单有8件时，需求8件只补单号，需求11件只新建3件',()=>{
 const orders=[purchaseLine(0,oaA,20),purchaseLine(8,oaB).with(0,'CGDD2')];
 for(const n of [8,11]){
  const out=buildSameSubject(orders,[fulfillmentLine(n)]);
  assertNetNew(out,n-8);
  assert.match(fulfillmentNotes(out),/徐英第2行.*CGDD2.*抵扣8件/);
  assert.equal(out.records.reduce((s,r)=>s+r.fqty,0),n);
  assert.equal(out.fulfillmentRows[0].rawOrder,'CGDD1');
  assert.equal(out.orderDetail.find(r=>r[ORDER.单据编号]==='CGDD2')[ORDER.剩余入库数量],8);
 }
});

test('候选只写海外事业一部，无法判断具体渠道时不能仅凭 OA 追加',()=>{
 const out=buildSameSubject([channelPo('001',5),channelPo('009',1).with(0,'CGDD2')],
  [channelFu('001',12,multi).with(6,'CGDD2'),channelFu('009',1,multi).with(6,'CGDD2')]);
 assert.doesNotMatch(actions(out),/5(?:调整到|→)12|行终止|暂缓新建/);
 assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD013670/);
});

function transitOptions({owner1='运营甲',owner2='运营甲',first,second,firstOrg='主体甲',secondOrg='主体甲',date1904=false,reverse=false}){
 const p=[
  [...purchaseLine(20).with(3,owner1),first,'2026/12/31',firstOrg],
  [...purchaseLine(15,oaB).with(0,'CGDD2').with(3,owner2),second,'2026/01/01',secondOrg],
  [...po('CGDD3',5,'甲有限公司','009'),'','','主体甲']
 ];
 const purchase=makeBook([...ph,'采购日期','创建时间','采购主体'],reverse?p.reverse():p,'采购订单.xlsx');
 purchase.book.Workbook={WBProps:{date1904}};
 const f=[fulfillmentLine(20).with(2,owner1),fulfillmentLine(15,oaB,'CGDD2').with(2,owner2),fulfillmentLine(8,'MDST-WCBH20260101003','CGDD3')];
 return build([],f,{purchase});
}

test('其他订单已全数占用，不因主体或运营相同而借单调增',()=>{
 for(const secondOrg of ['主体乙','','/']){
  const out=transitOptions({owner1:'运营乙',secondOrg,first:'2026/02/01',second:'2026/03/01'});
  assertNetNew(out,8);
  assert.match(actions(out),/采购主体：主体甲/);
 }
 const out=transitOptions({firstOrg:'主体乙',secondOrg:'主体丙'});
 assertNetNew(out,8);
 assert.match(actions(out),/采购主体：主体甲/);
});

test('原单主体缺失、冲突或涉及多家公司，均不能借用其他在途单追加',()=>{
 const a=po('CGDD2',5,'甲有限公司','009'),b=po('CGDD3',5,'甲有限公司','008');
 for(const [target,rows,ids] of [
  ['',[a.concat('')],'CGDD2'],
  ['甲',[a.concat('甲'),a.concat('乙')],'CGDD2'],
  ['甲',[a.concat('甲'),b.concat('乙')],'CGDD2+CGDD3'],
  ['甲',[a.concat('甲')],'CGDD2+CGDD3']
 ]){
  const purchase=makeBook([...ph,'采购组织'],[purchaseLine(30).concat(target),...rows]);
  const out=build([],[fulfillmentLine(30),fulfillmentLine(5,oaB,ids)],{purchase});
  assert.equal(out.canExport,true);
  assert.ok(out.subjectHints.some(h=>h.rows.some(r=>r.sheet==='徐英'&&r.row===3&&r.qty===5)));
  assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD1/);
  assert.doesNotMatch(actions(out),/跨订单追加|30→35|由30调整到35|历史采购主体|历史参考/);
 }
});

test('异主体未分配余量不能因 OA 相同被调增，也不能阻止按原主体补单',()=>{
 for(const oa of [oaA,oaB]){
  const purchase=makeBook([...ph,'采购组织'],[
   po('CGDD2',5,'甲有限公司','009').concat('主体甲'),purchaseLine(5,oa).concat('主体乙')
  ]);
  const out=build([],[fulfillmentLine(8,oaA,'CGDD2')],{purchase});
  assertNetNew(out,8);
  assert.match(actions(out),/采购主体：主体甲/);
  assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD1/);
 }
});

test('原单主体待核实，同 OA 余量不替代原单主体或自动抵扣',()=>{
 for(const org of ['','主体乙']){
  const purchase=makeBook([...ph,'采购组织'],[
   po('CGDD2',5,'甲有限公司','009').concat(''),purchaseLine(5).concat(org)
  ]);
  const out=build([],[fulfillmentLine(8,oaA,'CGDD2'),fu('CGDD2',5,'甲','009')],{purchase});
  assert.equal(out.canExport,true);
  assert.ok(out.subjectHints.some(h=>h.rows.some(r=>r.sheet==='徐英'&&r.row===2&&r.qty===8)));
  assert.doesNotMatch(actions(out),/5(?:调整到|→)8|跨订单追加|整单关闭|采购主体：主体乙/);
  assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD1/);
 }
});

test('原单已关闭且已入库，同 OA 其他主体未分配余量不能暂停新建',()=>{
 const purchase=makeBook([...ph,'采购组织'],[
  purchaseLine(0,oaA,10).with(9,'已关闭').concat('主体甲'),purchaseLine(5).with(0,'CGDD2').concat('主体乙')
 ]);
 const out=build([],[fulfillmentLine(8)],{purchase});
 assertNetNew(out,8);
 assert.match(actions(out),/采购主体：主体甲/);
 assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD2/);
});

test('运营相同或采购日期更新都不能调增其他已分配的采购订单，调换行序结论不变',()=>{
 for(const reverse of [false,true]){
  const out=transitOptions({owner2:'运营乙',first:'2026/2/26',second:'2026/3/17',reverse});
  assertNetNew(out,8);
  assert.doesNotMatch(fulfillmentNotes(out),/追加采购订单号\s*CGDD[12]/);
 }
});

test('按采购日期展示，兼容文本和两种 Excel 日期系统，创建时间不用于替代或跨单调整',()=>{
 const oct=(Date.UTC(2026,9,1)-Date.UTC(1899,11,30))/86400000;
 for(const [second,date1904] of [['2026年10月1日',false],['2026/10/1',false],[oct,false],[oct-1462,true]]){
  const out=transitOptions({first:'2026/9/30',second,date1904});
  assertNetNew(out,8);
  const lines=out.orderDetail.filter(r=>r[ORDER.物料编码]==='001');
  assert.equal(lines.find(r=>r[ORDER.单据编号]==='CGDD1')[ORDER.采购日期],'2026-09-30');
  assert.equal(lines.find(r=>r[ORDER.单据编号]==='CGDD2')[ORDER.采购日期],'2026-10-01');
 }
});

test('采购日期同日、缺少或异常时也不让用户手选其他单调增',()=>{
 for(const second of ['2026-03-17 15:13:14','2026/02/30','2026年12月','',0,'/']){
  const out=transitOptions({first:'2026/3/17',second});
  assertNetNew(out,8);
  assert.doesNotMatch(actions(out),/任选|手选|选择一张/);
 }
});

test('多单均已占用，履约指定的第三张单没有该物料，只新建8件',()=>{
 const p=[purchaseLine(20),purchaseLine(15,oaB).with(0,'CGDD2'),po('CGDD3',5,'甲有限公司','009')];
 const f=[fulfillmentLine(20),fulfillmentLine(15,oaB,'CGDD2'),fulfillmentLine(8,'MDST-WCBH20260101003','CGDD3')];
 const out=buildSameSubject(p,f);
 assertNetNew(out,8);
 assert.equal(out.orderDetail.filter(r=>r[ORDER.物料编码]==='001').length,2);
 assert.match(actions(out),/MDST-WCBH20260101003/);
});

test('追加不使用业务关闭行或数量异常行，不把无效或零需求计入在途',()=>{
 const f=[fulfillmentLine(30),fulfillmentLine(5,oaB,'CGDD2')];
 const p=po('CGDD2',5,'甲有限公司','009');
 for(const target of [purchaseLine(30).with(10,'业务关闭'),purchaseLine(30).with(6,25)]){
  assert.doesNotMatch(actions(buildSameSubject([target,p],f)),/由\d+调整到35|追加5件/);
 }
 for(const qty of [0,'错误']){
  assert.doesNotMatch(actions(buildSameSubject([purchaseLine(30),p],[f[0],f[1].with(7,qty)])),/追加|在途数量备注/);
 }
});

test('原单调增保留金蝶缺OA提醒，已终止行不复用',()=>{
 const p=[purchaseLine(30,'').concat('主体甲','正常'),purchaseLine(10,'').concat('主体甲','业务终止'),po('CGDD2',5,'甲有限公司','009').concat('主体甲','正常')];
 const purchase=source([],'po');
 purchase.book.Sheets.Sheet1=X.utils.aoa_to_sheet([[...ph,'采购组织','业务终止'],...p]);
 const out=build([],[fulfillmentLine(35,oaB)],{purchase});
 const need=out.summary.find(row=>row[SUM.物料编码]==='001');
 assert.match(need.at(-3),/金蝶缺OA号.*CGDD1.*MDST-WCBH20260101002/);
 assert.match(actions(out),/变更单第1行.*30(?:→|调整到|改为)35/);
 const rows=out.orderDetail.filter(r=>r[ORDER.物料编码]==='001');
 assert.equal(rows.length,1);
 assert.equal(rows[0][ORDER.需调整差额],5);
});

test('CGDD010842 新建建议按履约 OA 列出李奇每行未交付数量，跳过零需求并保留原行号',()=>{
 const id='CGDD010842',code='1007010012',a='MDST-WCBH20260109014',b='MDST-WCBH20251113009';
 const demand=(q,oa,owner='李佳艳',channel=americas)=>fu(id,q,'甲',code,divisionOne,channel,owner,0,oa);
 const fulfillment=source([],'f');
 X.utils.sheet_add_aoa(fulfillment.book.Sheets.李奇,[demand(50,a),demand(30,a,'王鑫',multi),demand(6,b),demand(0,a,'忽略')],{origin:'A214'});
 const out=build([po(id,8,'甲有限公司','009')],[],{fulfillment});
 for(const [sheet,idx] of [[out.summary,SUM],[out.detail,DIFF]]){
  const items=sheet.filter(x=>x[idx.物料编码]===code);
  assert.deepEqual(items.map(x=>x[idx.履约未交付数量]).sort((a,b)=>a-b),sheet===out.summary?[30,56]:[6,30,50]);
  for(const [line,q,ref,channel,owner] of [[214,50,a,americas,'李佳艳'],[215,30,a,multi,'王鑫'],[216,6,b,americas,'李佳艳']]){
   const note='OA备货流程号：'+ref+'｜履约表：李奇第'+line+'行未交付'+q+'件（事业部：海外事业一部｜销售分渠道：'+channel+'｜运营：'+owner+'）';
   const matches=items.filter(x=>x.at(-3).includes(note));
   assert.equal(matches.length,1,note);
   assert.equal(matches[0][idx.销售分渠道],channel);
  }
  assert.doesNotMatch(items.map(x=>x.at(-3)).join('\n'),/217行|忽略/);
 }
});

test('新建建议保留历史归属，用维度表或确认补齐缺失渠道，同渠道的不同运营可合并',()=>{
 const channels=makeBook(['运营','销售分渠道','事业部'],[['运营乙',multi,divisionOne],['运营丙',multi,divisionOne]]);
 const p=['001','002','003','004'].map(c=>po('CGDD1',0,'甲有限公司',c,'已关闭','正常',divisionOne,'金蝶运营',10,10));
 const f=[fu('CGDD1',1,'甲','001',divisionOne,americas,'运营乙'),fu('CGDD1',2,'甲','002',divisionOne,'','运营丙'),
  fu('CGDD1',3,'甲','003',divisionOne,'','/'),fu('CGDD1',4,'甲','004','国内事业部','国内事业部','运营甲\n运营丁')];
 const pending=build(p,f,{channels});
 assert.equal(pending.canExport,false);
 assert.deepEqual(pending.channelChoices.map(c=>[c.sheet,c.row,c.code,c.qty]),[['徐英',4,'003',3]]);
 const out=build(p,f,{channels,channelDecisions:{[pending.channelChoices[0].id]:multi}});
 assert.equal(out.canExport,true);
 assert.equal(f[2][1],'');
 const notes=out.summary.map(row=>row.at(-3)).filter(s=>s.includes('新建采购订单'));
 assert.equal(notes.length,3);
 assert.match(notes.join('\n'),/2条明细，共5件/);
 for(const [i,detail] of [
  '事业部：海外事业一部｜销售分渠道：海外事业一部*美洲部｜运营：运营乙',
  '事业部：海外事业一部｜销售分渠道：海外事业一部*多渠道部｜运营：运营丙',
  '事业部：海外事业一部｜销售分渠道：海外事业一部*多渠道部｜运营：待核实',
  '事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲、运营丁'
 ].entries()){
  const part=`徐英第${i+2}行未交付${i+1}件（${detail}）`;
  assert.equal(notes.filter(n=>n.includes(part)).length,1,part);
  assert.ok(out.detail.find(x=>x[DIFF.物料编码]===f[i][5]).at(-3).includes(part));
 }
});

test('新建来源中 DME BU 的事业部和渠道沿用全球招商事业部，运营取履约行',()=>{
 const f=fu('CGDD1',5,'甲','001','DME BU','DME BU','汪雨琪',0,oaA);
 const out=build([purchaseLine(0,oaA,10)],[f]);
 assert.match(out.summary[0].at(-3),/未交付5件（事业部：全球招商事业部｜销售分渠道：全球招商事业部｜运营：汪雨琪）/);
});

test('多 OA、跨跟单员同额需求保留每个来源，不把金蝶 OA 用作新单来源',()=>{
 const a=oaA+'+'+oaB,other='MDST-WCBH20260101099';
 const fulfillment=source([fulfillmentLine(5,a)],'f');
 X.utils.sheet_add_aoa(fulfillment.book.Sheets.李奇,[fulfillmentLine(5,a)],{origin:'A2'});
 const r=build([purchaseLine(0,other,20)],[],{fulfillment});
 for(const sheet of [r.summary,r.detail,r.orderDetail]){
  const note=sheet[0].at(-3);
  assert.ok(note.includes('OA备货流程号：'+oaA+'＋'+oaB+'｜履约表：徐英第2行未交付5件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）、李奇第2行未交付5件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）'),note);
  assert.equal(note.match(/未交付5件/g).length,2);
 }
});

test('同单缺物料时空白或异常余量不作零处理，确切零值可以提示新建，零需求仍结案',()=>{
 const old=po('CGDD1',5,'甲有限公司','009');
 for(const qty of ['',-3,'异常',0]){
  const out=build([old,po('CGDD2',qty,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,2,oaB)],[fulfillmentLine(6,'')]);
  const target=out.detail.find(r=>r[1]==='仅履约');
  if(qty===0)assert.match(target.at(-2),updateNewOrder);
  else{
   assert.match(target.at(-2),/CGDD2.*待核实/);
   assert.match(target.at(-3),/核实.*剩余入库数量/);
   assert.doesNotMatch(target.at(-3)+target.at(-2),/新建采购订单/);
  }
 }
 const done=build([old],[fulfillmentLine(0,'')]);
 assert.ok(!done.summary.some(r=>r[SUM.物料编码]==='001'));
});

test('同单缺物料与仅采购同维度数量抵消后仍保留核实提示，不能终止候选单',()=>{
 const out=build([po('CGDD1',5,'甲有限公司','009'),po('CGDD2',10,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,0,'')],[fulfillmentLine(10,'')]);
 const row=out.summary.find(r=>r[SUM.物料编码]==='001');
 assert.deepEqual(row.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,10,0]);
 assert.match(row.at(-2),/核实采购订单号和物料编码/);
 assert.match(row.at(-2),/CGDD2.*剩余入库数量10/);
 assert.doesNotMatch(row.at(-3),/行终止|新建采购订单/);
});

test('CGDD010816 按 OA 找到正确单号后，金蝶只列变更，履约只提示更正单号',()=>{
 const id='CGDD010816',old='CGDD009696',code='1002010088',oa='MDST-WCBH20260122002';
 const orders=[po(old,24,'甲有限公司','1002010083'),
  po(id,50,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',50,0,oa),
  po(id,40,'甲有限公司','1002010087','未关闭','正常','国内事业部','运营甲',40,0,oa),
  po(id,'','甲有限公司','1002010092','未关闭','业务关闭','国内事业部','运营甲',60,60,oa)];
 const out=build(orders,[fu(old,40,'甲',code,'国内事业部','国内事业部','运营甲',0,oa),
  fu(id,40,'甲','1002010087','国内事业部','国内事业部','运营甲',0,oa)]);
 const row=out.summary.find(r=>r[SUM.物料编码]===code);
 assert.deepEqual(row.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[50,40,-10]);
 for(const sheet of [out.summary,out.detail,out.orderDetail]){
  const changed=sheet.find(r=>r.includes(code));
  assert.equal(changed.at(-3),'1. 【CGDD010816】整单方案：下推金蝶变更单\n   · 1002010088（本行）：变更单第1行，先核实关联数量≤40，再将原采购数量50改为40，剩余入库数量为40');
  assert.equal(changed.at(-2),'1. 履约采购订单号填写有误：请将 CGDD009696 修正为 CGDD010816（按同OA号 MDST-WCBH20260122002 校验）');
 }
 const two=build(orders,[fu(old,40,'甲',code,'国内事业部','国内事业部','运营甲',0,oa),
  fu(id,45,'甲','1002010087','国内事业部','国内事业部','运营甲',0,oa)]);
 const plan=two.summary.find(r=>r[SUM.金蝶订单号]===id&&r.at(-3)).at(-3);
 assert.match(plan,/1002010088.*50→40/);
 assert.match(plan,/1002010087.*40→45/);
 assert.doesNotMatch(plan,/1002010092|CGDD009696|未找到物料编码/);
});

test('原单缺物料，按 OA 或多单中有效单号匹配后只在履约栏核对单号',()=>{
 for(const ids of ['CGDD1','CGDD1+CGDD2']){
  const out=build([po('CGDD1',5,'甲有限公司','009'),po('CGDD2',10,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,0,oaA)],
   [fulfillmentLine(10,oaA,ids)]);
  const row=out.summary.find(r=>r[SUM.物料编码]==='001');
  assert.deepEqual(row.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,10,0]);
  assert.equal(row[SUM.金蝶订单号],'CGDD2');
  for(const sheet of [out.summary,out.detail,out.orderDetail]){
   const matched=sheet.find(r=>r.includes('001'));
   assert.equal(matched.at(-3),'');
   assert.match(matched.at(-2),ids==='CGDD1'?/请将 CGDD1 修正为 CGDD2/:/CGDD1中未找到物料编码001，请核实采购订单号和物料编码/);
   assert.doesNotMatch(matched.at(-2),/剩余入库数量10/);
  }
  assert.doesNotMatch(row.at(-3)+row.at(-2),/新建|金蝶未查到采购订单号/);
 }
});

test('伊康多单：同四维合计27件，命中其中一个履约 OA 时不提示校准，保留斜杠原文',()=>{
 const old='CGDD014510',live='CGDD014570',other='CGDD014568',code='1002050058',oa='MDST-WCBH20260507002';
 const order=(id,q,total,received,ref)=>po(id,q,'伊康有限公司',code,'未关闭',q===''?'业务关闭':'正常','国内事业部','无',total,received,ref);
 const demand=(ids,q,ref)=>fu(ids,q,'伊康',code,'国内事业部','国内事业部','无',0,ref);
 const p=[order(old,'',4,4,oa),order(live,8,14,6,'/'),order(other,19,20,1,oa)];
 for(const ref of ['无',oa]){
  const out=build(p,[demand(old+'+'+live,8,ref),demand(other,19,oa)]);
  assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[27,27,0]);
  assert.deepEqual(out.detail[0].slice(DIFF.金蝶剩余入库数量,DIFF.差额+1),[8,8,0]);
  const target=out.orderDetail.find(r=>r[ORDER.单据编号]===live);
  assert.equal(target[ORDER.金蝶OA备货号],'/');
  for(const row of [out.summary[0],out.detail[0],target]){
   assert.equal(row[0],'一致');
   assert.equal(row.at(-3),'');
  }
  assert.doesNotMatch(actions(out),/金蝶补充信息|OA校准|改为|新建|行终止|下推/);
 }
 // 另一行同一物料有 OA，不能跨行借用。
 const missing=build(p.slice(1),[demand(live,8,'无'),demand(other,19,oa)]);
 assert.doesNotMatch(actions(missing),/改为.*MDST/);
});

test('金蝶斜杠只按本组唯一OA提示，多个OA、冲突、数量不明或多单未分清均不指定替换',()=>{
 const live=purchaseLine(8,'/',6);
 const old=ref=>po('CGDD2','','甲有限公司','001','未关闭','正常','国内事业部','运营甲',4,4,ref);
 const single=build([live],[fulfillmentLine(8)]);
 assert.match(single.summary[0].at(-3),/CGDD1.*备货流程号.*[/].*改为.*MDST-WCBH20260101001/);
 const repeated=build([live,po('CGDD1','','甲有限公司','001','未关闭','正常','国内事业部','运营甲',4,4,'/')],[fulfillmentLine(8)]);
 assert.match(repeated.orderDetail.find(r=>r[ORDER.剩余入库数量]===8).at(-3),/改为.*MDST/);
 assert.equal(repeated.orderDetail.length,1);
 const split=po('CGDD2',2,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',4,2,oaA);
 for(const [other,qty,ref] of [[old(oaB),8,oaA],[old(oaA+'+'+oaB),8,'无'],[old(oaA),null,'无'],[old(oaA),5,'无'],[split,10,'无']]){
  const out=build([live,other],[fulfillmentLine(qty,ref,'CGDD2+CGDD1')]);
  assert.doesNotMatch(actions(out),/改为.*MDST/);
 }
});

test('伊康：原单已入完，追加同主体同物料订单的3件未占用余量，提示金蝶补填备货OA',()=>{
 const old='CGDD014568',other='CGDD014510',code='1002030159',oa='MDST-WCBH20260507002';
 const purchase=makeBook([...ph,'采购组织'],[
  po(old,'','浙江伊康医疗科技有限公司',code,'未关闭','业务关闭','国内事业部','孙喜阳',10,10,oa),
  po(other,3,'浙江伊康医疗科技有限公司',code,'未关闭','正常','国内事业部','无',4,1,'无')
 ].map(row=>[...row,'主体甲']));
 const fulfillment=source([
  fu(other,0,'伊康',code,'国内事业部','国内事业部','无',10,'无'),
  fu(old,3,'伊康',code,'国内事业部','国内事业部','孙喜阳',7,oa)
 ],'f');
 const directory=makeBook(['供应商名称','供应商简称'],[['浙江伊康医疗科技有限公司','伊康']]);
 const original=structuredClone({purchase,fulfillment});
 const out=C.build({purchase,fulfillment,directory});
 assert.deepEqual({purchase,fulfillment},original);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[3,3,0]);
 assert.equal(out.orderDetail[0][ORDER.单据编号],other);
 for(const rows of [out.summary,out.detail,out.orderDetail]){
  assert.equal(rows.length,1);
  const row=rows[0];
  assert.match(row.at(-3),/CGDD014510.*MDST-WCBH20260507002.*补填/);
  assert.match(row.at(-2),/徐英第3行.*1002030159.*保留原单CGDD014568.*追加采购订单号.*CGDD014510.*抵扣3件/);
  assert.doesNotMatch(row.slice(-3,-1).join(' '),/新建|回填|行终止|下推|改为1|删除采购订单号/);
 }
});

test('采购主体缺失时，同量在途单须双向唯一且未被占用才能提示核实换单',()=>{
 const original=po('CGDD1',0,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,10,oaA);
 const other=po('CGDD2',3,'甲有限公司','001','未关闭','正常','国内事业部','无',4,1,'');
 const demand=fulfillmentLine(3);
 const change=(row,index,value)=>row.map((v,i)=>i===index?value:v);
 for(const [p,f] of [
  [[change(other,1,oaB)],[]],[[change(other,1,'不明编号')],[]],[[change(other,4,'乙有限公司')],[]],
  [[change(other,2,'海外事业二部')],[]],[[change(other,5,'002')],[]],[[change(other,8,2)],[]],
  [[change(other,9,'已关闭')],[]],[[other,change(other,0,'CGDD3')],[]],
  [[other],[fulfillmentLine(1,'','CGDD2')]],[[other],[fulfillmentLine(null,'','CGDD2')]],
  [[other,change(original,0,'CGDD3')],[fulfillmentLine(3,oaA,'CGDD3')]]
 ]){
  const out=build([original,...p],[demand,...f]);
  assert.doesNotMatch(actions(out),/核实金蝶采购单号/);
  assert.match(out.records.find(r=>r.poIds.includes('CGDD1')).action,/新建采购订单数量3/);
 }
 const same=build([original,change(other,1,oaA)],[demand]);
 assert.match(same.summary[0].at(-3),/核实金蝶采购单号.*CGDD2/);
 assert.doesNotMatch(JSON.stringify([same.summary,same.detail,same.orderDetail]),/新建采购订单|删除采购订单号|行终止|补填/);
});

test('原单已关闭时无论是否入完都先核实同量在途单，找不到才按入库进度判断',()=>{
 const old=po('CGDD1',0,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',10,10,oaA);
 const other=po('CGDD2',3,'甲有限公司','001','未关闭','正常','国内事业部','无',4,1,'');
 const done=build([old,other],[fulfillmentLine(3)]);
 assert.match(actions(done),/核实金蝶采购单号.*CGDD2/);
 assert.doesNotMatch(actions(done),/新建采购订单|行终止|下推/);
 old[7]=7;
 const partial=build([old,other],[fulfillmentLine(3)]);
 assert.match(actions(partial),/核实金蝶采购单号.*CGDD2/);
 assert.match(actions(partial),/补填备货OA号.*20260101001/);
 assert.doesNotMatch(actions(partial),/重启|行终止|新建采购订单/);
 assert.match(actions(build([old],[fulfillmentLine(3)])),/建议订单重启/);
});

test('瑞朗德：已关闭原单对应六种物料850件，未关闭单按OA核实，另五笔300件单独核对',()=>{
 const old='CGDD013513',live='CGDD014497',a='MDST-WCBH20260409005',b='MDST-WCBH20260506005';
 const p=[],f=[];
 const order=(id,code,oa,q)=>po(id,q,'瑞朗德有限公司',code,id===old?'已关闭':'未关闭','正常','国内事业部','王志豪',q,0,oa);
 for(const [code,qty] of [['1007010350',120],['1007010351',170],['1007010352',150],['1007010353',20],['1007010354',140],['1007010654',250]]){
  const split=qty===250;
  p.push(order(old,code,a,200),order(old,code,b,300),order(live,code,b,split?150:300),order(live,code,a,split?100:qty));
  f.push(fu(old,qty,'瑞朗德',code,'国内事业部','国内事业部','王志豪',0,b+'+'+a));
 }
 const out=build(p,f);
 assert.doesNotMatch(actions(out),/订单重启|行终止|下推|新建采购订单|合并调整/);
 assert.equal(out.summary.length,6);
 assert.equal(out.summary.filter(r=>r[SUM.差额]===-300).length,5);
 assert.equal(out.summary.reduce((n,r)=>n+r[SUM.金蝶剩余入库数量],0),2350);
 assert.equal(out.summary.reduce((n,r)=>n+r[SUM.履约未交付数量],0),850);
 for(const row of out.summary){
  assert.match(row.at(-2),/CGDD013513已关闭.*核实.*采购订单号.*改为CGDD014497/);
  if(row[SUM.差额]===0)assert.match(row.at(-3),/100＋150.*250/);
  else assert.match(row.at(-3),/单独核对.*300.*1500/);
 }
 for(const [name,id,qty,demand] of [['detail',DIFF.金蝶订单号,DIFF.金蝶剩余入库数量,DIFF.履约未交付数量],['orderDetail',ORDER.单据编号,ORDER.有效未交付数量,ORDER.基准履约未交付]]){
  const rows=out[name],original=rows.filter(r=>r[id]===old),open=rows.filter(r=>r[id]===live);
  assert.equal(original.length,name==='orderDetail'?0:6);
  assert.equal(open.length,12);
  const extra=open.filter(r=>r[qty]===300),covered=open.filter(r=>r[qty]!==300);
  assert.equal(covered.reduce((n,r)=>n+r[qty],0),850);
  assert.equal(extra.length,5);
  for(const r of [...original,...covered]){
   assert.match(r.at(-2),/CGDD013513已关闭.*核实.*采购订单号.*改为CGDD014497/);
   assert.doesNotMatch(r.at(-2),/删除|已全部入库/);
   if(r[demand]===250)assert.match(r.at(-3),/100＋150.*250/);
  }
  for(const r of extra){
   assert.match(r.at(-3),/单独核对.*300.*1500/);
   assert.doesNotMatch(r.at(-2),/改为|删除/);
  }
 }
});

test('已关闭单可用同主体多单余量抵扣，其他订单先满足自身需求，差额只计算一次',()=>{
 const closed=(id,q,oa)=>po(id,q,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',q,0,oa);
 const open=(id,q,oa)=>po(id,q,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',q,0,oa);
 const both=oaA+'+'+oaB,old=closed('CGDD1',8,both),demand=fulfillmentLine(8,both);
 const candidates=[open('CGDD2',3,oaA),open('CGDD2',5,oaB)];
 const split=buildSameSubject([old,...candidates,closed('CGDD3',3,oaA)],[demand,fulfillmentLine(3,oaA,'CGDD3')]);
 const two=buildSameSubject([old,open('CGDD2',3,oaA),open('CGDD3',5,oaB)],[demand]);
 const tie=buildSameSubject([old,open('CGDD2',8,oaA),open('CGDD2',8,oaB)],[demand]);
 const totals=out=>out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1);
 assert.deepEqual(totals(split),[8,11,3]);
 assert.match(split.summary[0].at(-2),/保留原单CGDD1.*追加采购订单号.*CGDD2.*抵扣8件/);
 assert.match(split.summary[0].at(-3),/添加3.*CGDD3已关闭.*重启/);
 assert.deepEqual(totals(two),[8,8,0]);
 assert.equal(two.summary[0].at(-3),'');
 assert.match(two.summary[0].at(-2),/CGDD2.*抵扣3件/);
 assert.match(two.summary[0].at(-2),/CGDD3.*抵扣5件/);
 assert.deepEqual(totals(tie),[16,8,-8]);
 assert.match(tie.summary[0].at(-3),/CGDD2.*行终止.*剩余8→0/s);
 assert.equal(tie.orderDetail.filter(r=>r.at(-3).includes('行终止')).length,1);
 const active=buildSameSubject([old,...candidates],[demand,fulfillmentLine(3,oaA,'CGDD2')]);
 assert.deepEqual(totals(active),[8,11,3]);
 assert.match(active.summary[0].at(-2),/CGDD1.*追加采购订单号.*CGDD2.*抵扣5件/);
 assert.match(active.summary[0].at(-3),/添加3.*CGDD1已关闭.*重启/);
 assert.doesNotMatch(actions(active),/行终止|新建采购订单|下推/);
 const diff=buildSameSubject([old,open('CGDD2',10,oaA)],[demand]);
 assert.deepEqual(totals(diff),[10,8,-2]);
 assert.match(diff.summary[0].at(-3),/CGDD2.*原采购数量10改为8/s);
 assert.doesNotMatch(actions(diff),/重启|行终止/);
 const other=buildSameSubject([old,open('CGDD2',8,'MDST-WCBH20260409007')],[demand]);
 assert.deepEqual(totals(other),[8,8,0]);
 assert.match(other.summary[0].at(-2),/CGDD2.*抵扣8件/);
 assert.match(other.summary[0].at(-3),/OA校准.*CGDD2.*MDST-WCBH20260409007.*履约表OA号/);
 assert.doesNotMatch(actions(other),/重启|行终止|新建采购订单/);
});

test('金蝶补好OA且履约改好单号后，已结案的零需求行不再向汇总带入补号提示',()=>{
 const out=build([
  po('CGDD014568','','甲有限公司','001','未关闭','业务关闭','国内事业部','运营甲',10,10,oaA),
  po('CGDD014510',3,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',4,1,oaA)
 ],[fulfillmentLine(0,'无','CGDD014510'),fulfillmentLine(3,oaA,'CGDD014510')]);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1),[3,3,0,'','']);
 assert.equal(out.summary[0][SUM.金蝶订单号],'CGDD014510');
 assert.equal(out.detail.length,0);
 assert.equal(out.orderDetail.length,1);
 assert.equal(out.stats.coveredFulfillmentRows,2);
 assert.equal(out.stats.coveredOpenPurchaseRows,2);
});

test('CGDD010786 已入完的物料汇总一次新建并分别提示回填，不能并入同一 OA 的调减行',()=>{
 const id='CGDD010786',oa='MDST-WCBH20260311008';
 const line=(code,q,received)=>po(id,received?'':q,'甲有限公司',code,'未关闭',received?'业务关闭':'正常','国内事业部','运营甲',q,received,oa);
 const demand=(code,q)=>fu(id,q,'甲',code,'国内事业部','国内事业部','运营甲',0,oa);
 const out=build([
  line('1002032611',20,0),line('1010010017',5,5),line('1010010017',5,5),line('1010010017',15,15),
  line('1010010018',10,10),line('1010010018',15,15),line('1010010018',30,30)
 ],[demand('1010010018',55),demand('1010010017',25),demand('1002032611',0)]);
 for(const [headers,rows] of [[C.SUMMARY,out.summary],[C.DETAIL,out.detail],[C.ORDER_DETAIL,out.orderDetail]]){
  const ai=headers.findIndex(h=>/金蝶.*(?:动作|建议)/.test(h)),fi=headers.indexOf('建议履约表动作');
  const matches=code=>rows.filter(r=>r[headers.indexOf('物料编码')]===code);
  for(const [code,qty] of [['1010010017',25],['1010010018',55]]){
   const found=matches(code);
   assert.equal(found.length,headers===C.ORDER_DETAIL?3:1);
   for(const row of found){
    if(headers===C.SUMMARY){
     if(code==='1010010017')assert.match(row[ai],/新建采购订单.*共80件[\s\S]*1010010017｜25件[\s\S]*1010010018｜55件/);
     else assert.equal(row[ai],'');
    }else assert.match(row[ai],new RegExp('新建采购订单数量'+qty+'(?!\\d)'));
    assert.doesNotMatch(row[ai],/合并调整|1002032611|不处理/);
    assert.match(row[fi],updateNewOrder);
    assert.match(row[fi],/CGDD010786/);
    assert.doesNotMatch(row[fi],/删除采购订单号/);
    assert.equal(row[headers.indexOf(headers===C.ORDER_DETAIL?'单据编号':'金蝶订单号')],id);
   }
  }
  const [cut]=matches('1002032611');
  assert.match(cut[ai],headers===C.SUMMARY?/建议整单关闭.*20件/:/原采购数量20，行终止（剩余20→0）/);
  assert.doesNotMatch(cut[ai],/1010010017|1010010018|新建采购订单/);
  assert.doesNotMatch(cut[fi],updateNewOrder);
 }
});

test('CGDD012968 跨渠道的四笔需求不能追加，最少新建行数按可留在原单的需求计算',()=>{
 const id='CGDD012968',ref='MDST-WCBH20260514010',p=[],f=[];
 const add=(code,qty,channel,done=false)=>{
  const american=channel===americas,owner=american?'赵恬幸':'王鑫',oa=american?ref:oaA;
  const q=done?200:qty;
  p.push(po(id,done?'':q,'甲有限公司',code,'未关闭',done?'业务关闭':'正常',divisionOne,owner,q,done?q:0,oa));
  f.push(fu(id,qty,'甲',code,divisionOne,channel,owner,0,oa));
 };
 for(const [code,original,extra] of [['1007010528',30,100],['1007010526',30,110],['1007010541',40,170],['1007010112',75,120]]){
  add(code,extra,americas,true);
  add(code,original,multi);
 }
 for(const code of ['001','002','003'])add(code,5,americas);
 const purchase=makeBook([...ph,'采购组织'],p.map(row=>[...row,'原单公司']));
 const result=build([],f,{purchase}),notes=result.summary.map(r=>r.at(-3)).filter(Boolean);
 assert.equal(notes.length,1);
 assert.match(notes[0],/新建采购订单（4条明细，共500件）.*采购主体：原单公司/);
 for(const [code,q] of [['1007010528',100],['1007010526',110],['1007010541',170],['1007010112',120]]){
  assert.ok(notes[0].includes(code+'｜'+q+'件｜'+americas));
 }
 for(const k of ['detail','orderDetail'])assert.equal(result[k].filter(row=>row.at(-3).includes('采购主体：原单公司')).length,4);
 assert.doesNotMatch(actions(result),/在途数量备注|下推金蝶变更单|调整到195|75→195|行终止/);
 for(const [sheet,col] of [['summary',SUM.OA备货流程号],['detail',DIFF.履约OA备货号],['orderDetail',ORDER.履约OA备货号]]){
  const moved=result[sheet].filter(r=>r[col]===ref);
  assert.equal(moved.filter(r=>updateNewOrder.test(r.at(-2))).length,4);
 }
 const closed=result.orderDetail.filter(r=>r[ORDER.业务关闭]==='业务关闭');
 assert.ok(closed.every(r=>r[ORDER.需调整差额]===null&&!r.at(-3).includes('行终止')));
 assert.equal(closed.length,4);
 assert.equal(result.orderDetail.filter(r=>r[ORDER.需调整差额]).length,0);
 assert.deepEqual(result.orderDetail.filter(r=>r[0]==='一致').map(r=>r[ORDER.剩余入库数量]).sort((a,b)=>a-b),[5,5,5,30,30,40,75]);
});

test('只有其他渠道同物料在途时原行不动，渠道未确定时提示补齐，不推断可追加',()=>{
 const done=channelPo('001',0,120),open=channelPo('001',75);
 open[1]=oaB;
 const extra=channelFu('001',120,americas),active=channelFu('001',75,multi);
 active[3]=oaB;
 const result=build([done,open],[extra,active]);
 assert.match(actions(result),/美洲部.*新建采购订单.*120件/);
 assert.doesNotMatch(actions(result),/变更单第|行终止|在途数量备注/);
 assert.equal(result.orderDetail.find(r=>r[ORDER.金蝶OA备货号]===oaA)[ORDER.需调整差额],null);
 assert.equal(result.orderDetail.find(r=>r[ORDER.金蝶OA备货号]===oaB)[ORDER.需调整差额],0);
 active[1]='';
 const missing=build([done,open],[extra,active]);
 assert.equal(missing.canExport,false);
 assert.deepEqual(missing.channelChoices.map(c=>[c.sheet,c.row]),[['徐英',3]]);
 assert.equal(missing.summary.length,0);
 const fixed=build([done,open],[extra,active],{channelDecisions:{[missing.channelChoices[0].id]:multi}});
 assert.equal(fixed.canExport,true);
 assert.equal(actions(fixed),actions(result));
});

test('在途追加跳过最后一条异渠道行，匹配同渠道在途行并在终止后重新编号',()=>{
 const other=channelPo('001',10),done=channelPo('001',0,120),active=channelPo('001',75);
 const d=channelFu('001',120,americas),f=channelFu('001',75,americas),g=channelFu('001',10,multi);
 active[1]=f[3]=oaB;
 other[1]=g[3]='MDST-WCBH20260515001';
 const out=build([done,active,other],[d,f,g]);
 assert.match(actions(out),/变更单第1行.*75→195/);
 assert.match(actions(out),/采购订单内第3行.*行终止.*多渠道部/);
 assert.doesNotMatch(actions(out),/10→130/);
});

test('同渠道承接行转到新单时，其原有需求和追加 OA 各算一次，已入库行保留',()=>{
 const done=channelPo('001',0,9),active=channelPo('001',3,2);
 const add=channelFu('001',8,americas),current=channelFu('001',3,americas);
 current[3]=active[1]=oaB;
 const others=['002','003','004'];
 const out=build([done,active,...others.map(c=>channelPo(c,5))],[add,current,...others.map(c=>channelFu(c,5,multi))]);
 const note=out.summary.map(r=>r.at(-3)).join('');
 assert.match(note,/销售分渠道设为海外事业一部\*多渠道部.*美洲部新建采购订单（2行，共11件）/);
 assert.match(note,/采购订单内第2行.*行终止（剩余3→0）.*新单第1行 3件/);
 assert.match(note,/新单第2行 8件/);
 for(const sheet of [out.summary,out.detail,out.orderDetail]){
  const all=sheet.map(row=>row.at(-3)).join('\n');
  assert.ok(all.includes('新单第1行 3件｜OA备货流程号：'+oaB+'｜履约表：徐英第3行未交付3件（事业部：海外事业一部｜销售分渠道：海外事业一部*美洲部｜运营：运营甲）'),all);
  assert.ok(all.includes('新单第2行 8件｜OA备货流程号：'+oaA+'｜履约表：徐英第2行未交付8件（事业部：海外事业一部｜销售分渠道：海外事业一部*美洲部｜运营：运营甲）'),all);
 }
 assert.doesNotMatch(actions(out),/在途数量备注|调整到13|变更单第/);
 assert.deepEqual(out.orderDetail.filter(r=>r[ORDER.需调整差额]).map(r=>r[ORDER.需调整差额]),[-3]);
});

test('同渠道同单同物料另有在途行，已入库的 OA 仍需交付时变更原单，不占用其他 OA 数量',()=>{
 const id='CGDD012968',code='1007010112',oa='MDST-WCBH20260514010',division='海外事业一部';
 const line=(ref,q,done=false)=>po(id,done?'':q,'甲有限公司',code,'未关闭',done?'业务关闭':'正常',division,done?'赵恬幸':'王鑫',q,done?q:'',ref);
 const demand=(ref,q)=>fu(id,q,'甲',code,division,multi,ref===oa?'赵恬幸':'王鑫',0,ref);
 const p=[line(oaA,30),line(oa,120,true),line(oaB,75)];
 const f=[demand(oaB,75),demand(oaA,30),demand(oa,120)];
 const result=build(p,f);
 assert.equal(result.summary.length,1);
 assert.deepEqual(result.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[105,225,120]);
 assert.deepEqual(result.summary[0][SUM.OA备货流程号].split('\n').sort(),[oaA,oaB,oa].sort());
 for(const rows of [result.summary,result.detail,result.orderDetail]){
  const row=rows===result.orderDetail?rows.find(r=>r[ORDER.金蝶OA备货号]===oaB):rows[0];
  const action=row.at(-3);
  if(rows===result.summary){
   assert.match(action,/CGDD012968.*变更单第2行.*1007010112.*王鑫｜采购75｜已入库0｜剩余入库75｜调整75→195/s);
   assert.doesNotMatch(action,/Sheet1|第4行/);
  }else assert.match(action,/CGDD012968.*1007010112.*下推金蝶变更单.*变更单第2行.*由75调整到195/s);
  assert.doesNotMatch(row.slice(-3,-1).join(' '),/新建采购订单|回填|订单重启|删除采购订单号/);
  assert.doesNotMatch(action,/新增行|新增一行|新建|改为15/);
 }
 assert.deepEqual(result.orderDetail.filter(r=>r[ORDER.需调整差额]).map(r=>[r[ORDER.金蝶OA备货号],r[ORDER.需调整差额]]),[[oaB,120]]);
 assert.deepEqual(result.orderDetail.map(r=>[r[ORDER.金蝶OA备货号],r[ORDER.剩余入库数量]]),[[oaA,30],[oaB,75]]);
 assert.equal(result.orderDetail.find(r=>r[ORDER.金蝶OA备货号]===oaA).at(-3),'');
});

test('两个已入完 OA 调到同一条部分入库行，按来源行只变更一次，不动已关闭、零余量行',()=>{
 const oaC='MDST-WCBH20260514010';
 const closed=purchaseLine(90,oaB);
 closed[9]='已关闭';
 const p=[purchaseLine(0,oaA,5),purchaseLine(40,oaB,15),purchaseLine(0,oaC,10),closed,purchaseLine(0,oaB,12)];
 const result=build(p,[fulfillmentLine(5),fulfillmentLine(40,oaB),fulfillmentLine(10,oaC)]);
 const changed=result.orderDetail.filter(r=>r[ORDER.需调整差额]);
 assert.equal(changed.length,1);
 assert.equal(changed[0][ORDER.需调整差额],15);
 const note=changed[0].at(-3);
 assert.match(note,/变更单第1行.*累计入库15.*由55调整到70/);
 assert.equal(result.summary.length,1);
 assert.match(result.summary[0].at(-3),/55→70，剩余55/);
 assert.deepEqual(result.summary[0][SUM.OA备货流程号].split('\n'),[oaA,oaB,oaC]);
 assert.deepEqual(result.fulfillmentRows.map(x=>[x.rawOa,x.qty]),[[oaA,5],[oaB,40],[oaC,10]]);
 assert.doesNotMatch(actions(result),/新建采购订单|新增一行|行终止/);
});

test('同单在途需数量可靠，不跨物料、供应商、已终止行。未认领的原行不重复建议终止',()=>{
 const done=purchaseLine(0,oaA,120),open=purchaseLine(75,oaB);
 const suggest=row=>build([done,row],[fu('CGDD1',120,'甲有限公司')]);
 const alone=suggest(open);
 assert.deepEqual(alone.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[75,120,45]);
 assert.match(actions(alone),/变更单第1行.*由75调整到120/);
 assert.doesNotMatch(actions(alone),/调整到195/);
 assert.doesNotMatch(actions(alone),/行终止|新建采购订单/);
 const invalid=[...open];invalid[7]=40;
 assert.match(actions(suggest(invalid)),/第3行.*核实/);
 assert.doesNotMatch(actions(suggest(invalid)),/新建采购订单|调整到120|调整到195/);
 for(const [i,value] of [[4,'乙有限公司'],[5,'002'],[9,'已关闭'],[8,0]]){
  const other=[...open];other[i]=value;
  assert.match(suggest(other).summary.find(r=>r[SUM.OA备货流程号].split('\n').includes(oaA)).at(-3),/新建采购订单数量120/);
 }
 const purchase=makeBook([...ph,'业务终止'],[[...done,'正常'],[...open,'业务终止']]);
 assert.match(actions(build([],[fulfillmentLine(120)],{purchase})),/新建采购订单数量120/);
});

test('剩余为空或零不能单独证明入库完毕，同单增量叠加到目标行自身的调整后数量',()=>{
 const original=(left,received)=>po('CGDD1',left,'甲有限公司','001','未关闭','业务关闭','国内事业部','运营甲',10,received);
 const missingOa=build([original('',10)],[fulfillmentLine(6,'')]);
 for(const rows of [missingOa.summary,missingOa.detail,missingOa.orderDetail]){
  const note=rows[0].at(-2);
  assert.match(note,updateNewOrder);
  assert.ok(note.includes('补充OA号：'+oaA),note);
 }
 for(const left of ['',0]){
  const r=build([original(left,10),purchaseLine(7,oaB)],[fulfillmentLine(6),fulfillmentLine(5,oaB)]);
  assert.equal(r.summary.length,1);
  const [done]=r.summary;
  assert.match(done.at(-3),/原单.*7→11/s);
  assert.doesNotMatch(done.at(-2),updateNewOrder);
  assert.deepEqual(done.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[7,11,4]);
  assert.deepEqual(done[SUM.OA备货流程号].split('\n'),[oaA,oaB]);
  assert.deepEqual(r.fulfillmentRows.map(x=>[x.rawOa,x.qty]),[[oaA,6],[oaB,5]]);
  assert.match(r.orderDetail.find(row=>row[ORDER.金蝶OA备货号]===oaB).at(-3),/由7调整到11/);
  assert.doesNotMatch(actions(r),/调减|行终止|新建采购订单/);
  for(const received of ['',5]){
   const uncertain=build([original(left,received)],[fulfillmentLine(6)]);
   assert.doesNotMatch(actions(uncertain),/新建采购订单/);
   assert.doesNotMatch(uncertain.summary[0].at(-2),updateNewOrder);
  }
 }
});

test('同一采购单不同 OA 的调增和调减在汇总只提醒一次，两张明细表仍分别提示',()=>{
 const p=[purchaseLine(10),po('CGDD1',5,'甲有限公司','102','未关闭','正常','国内事业部','运营甲',8,3,oaB)];
 const f=[fulfillmentLine(8),fu('CGDD1',7,'甲','102','国内事业部','国内事业部','运营甲',3,oaB)];
 const out=build(p,f);
 assert.match(out.summary[0].at(-3),/001.*10→8/);
 assert.match(out.summary[0].at(-3),/102.*8→10/);
 assert.equal(out.summary[1].at(-3),'');
 for(const [headers,rows] of [[C.DETAIL,out.detail],[C.ORDER_DETAIL,out.orderDetail]]){
  assert.equal(rows.length,2);
  const [cut,add]=['001','102'].map(code=>rows.find(r=>r[headers.indexOf('物料编码')]===code).at(-3));
  assert.match(cut,/原采购数量10改为8/);
  assert.doesNotMatch(cut,/102|合并调整/);
  assert.match(add,/由8调整到10/);
  assert.doesNotMatch(add,/001|合并调整/);
 }
});

test('采购订单号交叉且各自数量一致，只在履约建议提示，不能带入同单其他物料的调单动作',()=>{
 for(const secondOa of [oaB,oaA]){
  const result=build([
   po('CGDD1',5,'甲','001'),
   po('CGDD2',7,'甲','002','未关闭','正常','国内事业部','运营甲',12,5,secondOa),
   po('CGDD1',5,'甲','003')
  ],[
   fu('CGDD2',5),fu('CGDD1',7,'甲','002','国内事业部','国内事业部','运营甲',5,secondOa),
   fu('CGDD1',2,'甲','003')
  ]);
  assert.equal(result.stats.wrongPoCount,0);
  assert.equal(result.stats.matched,2);
  assert.equal(result.stats.diffCount,1);
  assert.ok(result.records.find(r=>r.code==='003').action.includes('变更'));
  for(const [headers,rows] of [[C.SUMMARY,result.summary],[C.DETAIL,result.detail],[C.ORDER_DETAIL,result.orderDetail]]){
   const pair=rows.filter(row=>['001','002'].includes(row[headers.indexOf('物料编码')]));
   assert.equal(pair.length,2);
   for(const row of pair){
    assert.equal(row[0],'一致');
    assert.equal(row[headers.findIndex(h=>/金蝶.*(?:动作|建议)/.test(h))],'');
    const note=row[headers.indexOf('建议履约表动作')];
    assert.match(note,/采购订单号交叉/);
    assert.match(note,/CGDD1/);
    assert.match(note,/CGDD2/);
    assert.doesNotMatch(note,/有误|删除|补充/);
   }
  }
 }
});

test('交叉必须双向唯一且逐笔匹配，单向、跨供应商、歧义、数量异常均不豁免',()=>{
 const p1=po('CGDD1',5,'甲','001'),p2=po('CGDD2',5,'甲','002');
 const f1=fu('CGDD2',5),f2=fu('CGDD1',5,'甲','002');
 for(const [ps,fs] of [
  [[p1,p2],[f1,fu('CGDD3',5,'甲','002')]],
  [[p1,p2],[f1,fu('CGDD1',5,'乙','002')]],
  [[p1,po('CGDD2',5,'乙','002')],[f1,fu('CGDD1',5,'乙','002')]],
  [[p1,po('CGDD2',5,'甲','002','已关闭')],[f1,f2]],
  [[p1,p2],[f1,fu('CGDD1+CGDD3',5,'甲','002')]],
  [[p1,p2,po('CGDD2',5,'甲','003')],[f1,f2,fu('CGDD1',5,'甲','003')]],
  [[p1,p2],[f1,fu('CGDD1',4,'甲','002')]],
  [[p1,p2],[f1,fu('CGDD1','','甲','002')]],
  [[p1,po('CGDD2',0,'甲','002')],[f1,fu('CGDD1',0,'甲','002')]],
  [[p1,p2],[f1,f2,fu('',5,'甲','002')]]
 ]){
  const result=build(ps,fs);
  assert.equal(result.records.find(r=>r.code==='001').status,'单号有误');
  assert.ok(result.records.every(r=>!r.fulfillmentAction.includes('采购订单号交叉')));
 }
});

test('双号均为订单调整时单列数量差异并建议新建，不占用同维度的无 OA 金蝶单',()=>{
 const r=build([purchaseLine(10,'')],[fulfillmentLine(10,' 订单调整 ','订单调整'),fulfillmentLine(10,'','')]);
 const adjustment=r.records.find(x=>x.status==='数量差异');
 assert.equal(r.stats.errorCount,0);
 assert.equal(r.records.length,2);
 assert.equal(r.records.find(x=>x.status==='一致').pqty,10);
 assert.deepEqual([adjustment.pqty,adjustment.fqty,adjustment.poIds],[null,10,[]]);
 assert.equal(adjustment.action,'1. 物料001新建采购订单数量10件。采购主体：待核实｜OA备货流程号：未填写｜履约表：徐英第2行未交付10件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）');
 assert.match(adjustment.fulfillmentAction,updateNewOrder);
 assert.match(r.summary.find(row=>row[SUM.差额]===10).at(-3),/新建采购订单数量10件/);
 const detail=r.detail.find(row=>row[0]==='数量差异');
 assert.equal(detail[C.DETAIL.indexOf('调整金蝶建议')],adjustment.action);
 assert.match(detail[C.DETAIL.indexOf('履约来源')],/徐英.*第2行/);
});

test('履约采购订单号注明差异需要新增采购订单时，不用相同物料的旧订单抵消',()=>{
 for(const [note,oa,qty] of [['差异，需要新增采购订单','/',8],['差异, 需要新增采购订单','',1]]){
  const r=build([purchaseLine(qty,'')],[fulfillmentLine(qty,oa,note)]);
  assert.equal(r.stats.errorCount,0);
  const row=r.records.find(x=>x.fulfillment.length);
  assert.equal(row.status,'数量差异');
  assert.equal(row.action,'1. 物料001新建采购订单数量'+qty+'件。采购主体：待核实｜OA备货流程号：未填写｜履约表：徐英第2行未交付'+qty+'件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）');
  assert.match(row.fulfillmentAction,updateNewOrder);
  assert.equal(row.fqty,qty);
  assert.equal(row.purchase.length,0);
  assert.match(row.basis,/新增采购订单/);
  assert.doesNotMatch(row.basis,/均为订单调整/);
  assert.equal(r.summaryRecords.length,1);
  assert.equal(r.summaryRecords[0].status,'数量差异');
  assert.match(r.summaryRecords[0].action,/新建采购订单/);
  assert.match(r.summaryRecords[0].fulfillmentAction,/查漏/);
 }
 const note='差异，需要新增采购订单';
 assert.equal(build([purchaseLine(8)],[fulfillmentLine(8,oaA,note)]).summaryRecords[0].status,'一致');
 for(const row of [fulfillmentLine(-1,'/',note),fulfillmentLine(8,'/','差异，不需要新增采购订单')]){
  const r=build([], [row]);
  assert.equal(r.summaryRecords[0].status,'信息异常');
  assert.doesNotMatch(actions(r),/新建采购订单/);
 }
});

test('金蝶仅跳过暂存且单据编号空白的行，排除在匹配与统计外，读取错误仍报异常',()=>{
 const purchase=makeBook([...ph,'单据状态'],[
  [...po('',2),'暂存'],[...po('  ',3),' 暂存 '],[...po('CGDD123',5),'暂存'],
  [...po('',4,'乙','002'),'已审核'],[...po('',8,'丙','003'),'暂存']
 ]);
 purchase.book.Sheets.Sheet1.A6={t:'e',v:23,w:'#REF!'};
 const original=structuredClone(purchase);
 const r=C.build({purchase,fulfillment:source([fulfillmentLine(5,oaA,'CGDD123')],'f')});
 assert.equal(r.stats.purchase,3);
 assert.equal(r.stats.errorCount,2);
 assert.deepEqual(r.summaryRecords.filter(x=>x.code==='001').map(x=>[x.status,x.pqty,x.poIds]),[['一致',5,['CGDD123']]]);
 assert.match(r.summaryRecords.find(x=>x.code==='003').action,/读取失败/);
 assert.deepEqual(purchase,original);
 assert.equal(build([po('')],[]).stats.errorCount,1);
});

test('订单调整不掩盖异常，不影响单个标记、普通无单号和有效单号匹配',()=>{
 for(const row of [fulfillmentLine(2,'','订单调整'),fulfillmentLine(2,'订单调整','订单调整中'),
  ...[null,'abc',-1].map(q=>fulfillmentLine(q,'订单调整','订单调整')),
  fu('订单调整',3,'甲','','国内事业部','国内事业部','运营甲',0,'订单调整')]){
  const r=build([], [row]);
  assert.equal(r.summaryRecords[0].status,'信息异常');
  assert.doesNotMatch(actions(r),/新建采购订单/);
 }
 assert.doesNotMatch(actions(build([],[fulfillmentLine(0,'订单调整','订单调整')])),/新建采购订单/);
 const withoutNumbers=build([],[fulfillmentLine(3,'','')]);
 assert.match(actions(withoutNumbers),/新建采购订单数量3件/);
 assert.match(withoutNumbers.summary[0].at(-2),updateNewOrder);
 assert.equal(build([purchaseLine(2)],[fulfillmentLine(2,oaA,'订单调整')]).summaryRecords[0].status,'一致');
});

function withStages(rows,stages){
 const input=source(rows,'f');
 // 故意将四项打乱，并在中间插入不参与求和的列。
 X.utils.sheet_add_aoa(input.book.Sheets.徐英,[
  ['完工未发产品','生产中产品','其他数量','已下单未备料未生产','已备料未生产'],
  ...stages.map(([a,b,c,d])=>[d,c,1000,a,b])
 ],{origin:'J1'});
 return input;
}

test('双方数量有差异时仍以未交付数量为准，分项多填少填均不影响两列建议',()=>{
 const p=[purchaseLine(209)],f=[fulfillmentLine(200,oaA,'CGDD9'),fulfillmentLine(10,oaA,'CGDD9')];
 const before=build(p,f),after=build(p,f,{fulfillment:withStages(f,[[0,0,0,0],[50,50,50,60]])});
 assert.equal(after.summary[0][0],'数量差异');
 for(const key of ['summary','detail','orderDetail']){
  assert.equal(after[key].length,1);
  assert.deepEqual(after[key],before[key]);
 }
});

test('双方数量一致或双零时不提示生产进度差额，单号交叉仍提示',()=>{
 const demand=[fulfillmentLine(1)];
 const same=build([purchaseLine(1)],demand,{fulfillment:withStages(demand,[[0,0,0,0]])});
 assert.equal(same.summary[0][0],'一致');
 assert.equal(same.summary[0].at(-2),'');
 assert.equal(same.orderDetail[0].at(-2),'');
 assert.equal(same.detail.length,0);
 assert.equal(same.stats.calibrationNeededCount,0);
 for(const q of [0,5]){
  const f=[fu('CGDD1',q,'甲','001','国内事业部','国内事业部','运营甲',88)];
  const r=build([purchaseLine(q)],f,{fulfillment:withStages(f,[[1,2,3,4]])});
  assert.equal(r.stats.matched,q===0?0:1);
  assert.equal(actions(r).trim(),'');
  assert.equal(r.detail.length,0);
  for(const rows of [r.summary,r.orderDetail]){
   if(q===0)assert.deepEqual(rows,[]);
   else assert.equal(rows[0].at(-2),'');
  }
 }
 const p=[purchaseLine(5),po('CGDD2',7,'甲有限公司','002')];
 const f=[fu('CGDD2',5),fu('CGDD1',7,'甲','002')];
 const r=build(p,f,{fulfillment:withStages(f,[[0,0,0,0],[1,2,3,1]])});
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  assert.ok(rows.every(row=>row[0]==='一致'&&row.at(-2).includes('采购订单号交叉')));
  assert.ok(rows.every(row=>!row.at(-2).includes('履约数量不一致')));
 }
});

test('同物料两笔订单数量均一致，分项空白不产生差异，保留原汇总顺序',()=>{
 const p=[po('CGDD1',5,'甲'),po('CGDD2',5,'甲')],f=[fu('CGDD1'),fu('CGDD2')];
 const after=build(p,f,{fulfillment:withStages(f,[[1,2,2,0],[null,null,null,null]])});
 assert.equal(after.summary[0][SUM.金蝶订单号],'CGDD1\nCGDD2');
 assert.equal(after.detail.length,0);
 assert.equal(after.summary[0].at(-2),'');
 assert.ok(after.orderDetail.every(row=>row.at(-2)===''));
});

test('汇总相等但单笔有差异或金蝶数量缺失时，不额外比较四项进度',()=>{
 const p=[po('CGDD1',6,'甲'),po('CGDD2',4,'甲')],f=[fu('CGDD1'),fu('CGDD2')];
 const r=build(p,f,{fulfillment:withStages(f,[[1,2,2,0],[0,0,0,0]])});
 assert.equal(r.summary[0][0],'一致');
 assert.doesNotMatch(r.summary[0].at(-2),/履约数量不一致/);
 assert.equal(r.detail.length,2);
 for(const rows of [r.orderDetail,r.detail]){
  assert.ok(rows.every(row=>row[0]==='数量差异'&&!row.at(-2).includes('履约数量不一致')));
 }
 const blank=build([po('CGDD1','')],[f[0]],{fulfillment:withStages([f[0]],[[0,0,0,0]])});
 assert.doesNotMatch(blank.summary[0].at(-2),/履约数量不一致/);
});

test('履约分项按表头读取，重算公式，空白跳过，合并数量只计一次，公式错误不冒充零',()=>{
 const f=[fulfillmentLine(250.3),fulfillmentLine(0)];
 const input=withStages(f,[['物料通用 约250套',0.1,0.2,null],[null,null,null,null]]);
 const s=input.book.Sheets.徐英;
 s['!merges']=[X.utils.decode_range('M2:M3')];
 s.K2={t:'n',v:99,f:'1/5'};
 const check=()=>build([purchaseLine(250.3)],f,{fulfillment:input});
 assert.equal(check().summary[0].at(-2),'');
 assert.equal(s.K2.v,99);
 s.K2.f='#REF!';
 const invalid=check();
 assert.match(invalid.summary[0].at(-2),/K2.*无法核对/);
 assert.doesNotMatch(invalid.summary[0].at(-2),/四项合计 250/);
 assert.equal(invalid.stats.matched,1);
 assert.equal(invalid.canExport,true);
 delete s.K1;
 const incomplete=check();
 assert.equal(incomplete.summary[0].at(-2),'');
 assert.ok(incomplete.dimensionWarnings.some(t=>t.includes('徐英')&&t.includes('生产中产品')));
});

test('未交付数量异常仍关联原采购行，不能把未知数量当作零或用部分数量调单',()=>{
 for(const bad of [null,'','  ','abc',-1])for(const id of ['CGDD1',''])for(const valid of [[],[fulfillmentLine(3,oaA,id)]]){
  const r=build([purchaseLine(10)],[...valid,fulfillmentLine(bad,oaA,id)]);
  assert.equal(r.stats.onlyPurchaseCount,0);
  assert.equal(r.summaryRecords[0].status,'信息异常');
  assert.equal(r.summaryRecords[0].pqty,10);
  assert.equal(r.summaryRecords[0].fqty,null);
  assert.equal(r.summaryRecords[0].difference,null);
  assert.doesNotMatch(actions(r),/行终止|变更单|改为|新建采购订单|履约一致/);
 }
 const zero=build([purchaseLine(10)],[fulfillmentLine(0)]);
 assert.match(zero.summary[0].at(-3),/建议整单关闭.*10件/);
 assert.match(zero.detail[0].at(-3),/行终止/);
 const mixed=build([purchaseLine(3),purchaseLine(7,oaB),po('CGDD1',5,'甲有限公司','002')],
  [fulfillmentLine(null),fulfillmentLine(4,oaB),fu('CGDD1',3,'甲','002')]);
 const bad=mixed.summaryRecords.find(r=>r.code==='001'&&r.oaIds.includes(oaA));
 assert.doesNotMatch(bad.action,/001[^\n]*(?:行终止|改为|履约一致|调整到)/);
 assert.match(mixed.summaryRecords.map(r=>r.action).join('\n'),new RegExp('001.*'+oaB+'.*7→4'));
 assert.match(mixed.records.find(r=>r.code==='001'&&r.oaIds.includes(oaB)).action,/原采购数量7改为4/);
 assert.match(actions(mixed),/002[^\n]*改为8/);
});

// 已明确取消的需求在履约原表中填 0。仅缺少记录的在途行应提示查漏，不得用于关单。
const cancelled=([id,oa,division,owner,,code])=>fu(id,0,'甲',code,division,division,owner,0,oa);
test('整单剩余全部拟终止时，汇总仅提示整单关闭，含跨 OA、同物料多行和已入库完的其他行',()=>{
 const id='CGDD014270';
 const line=(code,q,oa=oaA)=>po(id,q,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',q,0,oa);
 const p=[line('001',5),line('001',5),line('002',10,oaB),
  po(id,'','甲有限公司','003','未关闭','正常','国内事业部','运营甲',8,8),
  po(id,15,'甲有限公司','004','已关闭','正常','国内事业部','运营甲',15,0)];
 const r=build(p,[cancelled(p[0]),cancelled(p[2])]);
 const notes=r.summary.map(row=>row.at(-3)).filter(Boolean);
 assert.deepEqual(notes,['1. 【CGDD014270】建议整单关闭（整单剩余入库20件，3行拟终止合计20件）']);
 assert.equal(C.summaryAction(r.summaryLayout.findLast(Boolean).parts,new Set()),notes[0]);
 for(const rows of [r.detail,r.orderDetail]){
  assert.doesNotMatch(JSON.stringify(rows),/整单关闭/);
  assert.match(rows.map(row=>row.at(-3)).join(' '),/行终止/);
 }
 assert.match(build(p.slice(0,2),[cancelled(p[0])]).summary[0].at(-3),/整单关闭.*10件，2行拟终止合计10件/);
});
test('仅金蝶有在途数量时查漏，只有履约明确填零的物料才能终止，缺明细时不整单关闭',()=>{
 const p=[purchaseLine(30),po('CGDD1',10,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',10,0)];
 const missing=build(p,[]);
 assert.equal(missing.summary.length,2);
 for(const [rows,columns] of [[missing.summary,SUM],[missing.detail,DIFF],[missing.orderDetail,ORDER]]){
  assert.equal(rows.length,2);
  for(const row of rows){
   assert.equal(row.at(-3),'');
   assert.equal(row[columns.履约未交付数量??columns.基准履约未交付],null);
   const code=row[columns.物料编码],count=code==='001'?30:10;
   assert.match(row.at(-2),/查漏|漏记/);
   assert.match(row.at(-2),new RegExp('CGDD1.*'+code+'.*剩余入库'+count));
  }
 }
 const partial=build(p,[fulfillmentLine(0)]);
 assert.doesNotMatch(actions(partial),/整单关闭/);
 assert.match(partial.summary.find(r=>r[SUM.物料编码]==='001').at(-3),/采购订单内第1行.*行终止（剩余30→0）/);
 assert.match(partial.summary.find(r=>r[SUM.物料编码]==='002').at(-2),/查漏.*CGDD1.*002.*10件/);
});

test('CGDD013777 终止145件，另有15改5及未变更的25件，不建议整单关闭',()=>{
 const id='CGDD013777',line=(code,q)=>po(id,q,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',q,0);
 const p=Array.from({length:7},(_,i)=>line(String(1002010136+i),10));
 for(const code of ['1002010125','1002010127','1002010128','1002010123','1002010124'])p.push(line(code,15));
 const keep=[['1002010090',5],['1002010091',5],['1002010122',15]];
 const r=build([...p,line('1002010126',15),...keep.map(([code,q])=>line(code,q))],
  [...p.map(cancelled),...[...keep,['1002010126',5]].map(([code,q])=>fu(id,q,'甲',code))]);
 assert.equal(r.summary.reduce((n,row)=>n+row[SUM.金蝶剩余入库数量],0),185);
 const notes=r.summary.map(row=>row.at(-3)).filter(Boolean);
 assert.equal(notes.length,1);
 assert.match(notes[0],/下推金蝶变更单（13条明细）/);
 assert.match(notes[0],/1002010126.*15→5/);
 assert.doesNotMatch(notes[0],/整单关闭/);
});

test('整单校验包含未变更的正余量，不确定的剩余量或未入库合计为零时不建议整单关闭',()=>{
 const stop=purchaseLine(10);
 for(const balance of [5,'','不可识别',-1]){
  const other=po('CGDD1',balance,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',5,0,oaB);
  const result=build([stop,other],[cancelled(stop),fu('CGDD1',5,'甲','002','国内事业部','国内事业部','运营甲',0,oaB)]);
  assert.doesNotMatch(actions(result),/整单关闭/);
 }
 assert.doesNotMatch(actions(build([purchaseLine(0,oaA,5)],[fulfillmentLine(0)])),/整单关闭/);
 assert.match(build([purchaseLine(10,oaA,3)],[fulfillmentLine(0)]).summary[0].at(-3),/整单关闭.*10件/);
});

test('同单跨物料和 OA，行终止用全部原行，变更单只计可变更的正余量行',()=>{
 const p=(id,code,n,oa=oaA,biz='正常',term='正常',closed='未关闭')=>
  [...po(id,n,'甲有限公司',code,closed,biz,'国内事业部','甲',Number(n)+5,5,oa),term];
 const purchase=makeBook([...ph,'业务终止'],[
  p('CGDD1','A',0,oaA,'业务关闭'),p('CGDD1','B',20,oaA,'正常','业务终止'),
  p('CGDD1','C',20,oaA,'正常','正常','已关闭'),p('CGDD1','D',10),
  p('CGDD2','E',15),p('CGDD1','零',0),p('CGDD1','空',''),p('CGDD1','F',20,oaB),p('CGDD1','G',5,oaA,'业务关闭'),
  p('CGDD1','H',30)
 ]);
 const res=build([],[fu('CGDD2',0,'甲','E'),fu('CGDD1',0,'甲','G'),fu('CGDD1',0,'甲','H'),fu('CGDD1',10,'甲','D'),fu('CGDD1',25,'甲','F','国内事业部','国内事业部','甲',0,oaB)],{purchase});
 const byCode=code=>res.orderDetail.find(r=>r[ORDER.物料编码]===code);
 assert.match(byCode('E').at(-3),/采购订单内第1行.*原采购数量20，行终止（剩余15→0）/);
 assert.match(byCode('F').at(-3),/变更单第2行.*25调整到30/);
 assert.match(byCode('G').at(-3),/采购订单内第8行.*请先取消业务关闭/);
 assert.doesNotMatch(byCode('G').at(-3),/变更单第\d+行/);
 assert.match(byCode('H').at(-3),/采购订单内第9行.*原采购数量35，行终止（剩余30→0）/);
 assert.match(byCode('H').at(-1),/Sheet1｜第11行/);
 const summary=res.summary.map(r=>r.at(-3)).join('\n');
 assert.match(summary,/变更单第2行｜F｜.*25→30/);
 assert.match(summary,/采购订单内第9行｜H｜.*行终止（剩余30→0）/);
});

test('CGDD013639 先终止原单第2、3、8行，再操作变更单第1、2行，和重新导入已终止的采购单一致',()=>{
 const id='CGDD013639',codes=['1007010650','1007010651','1007010652','1007010653','1007010171','1007010172','1007010170','1007010262','1007010264'];
 const p=[20,10,20,30,5,10,10,50,15].map((q,i)=>{
  const done=i>=4&&i<=6,received=done?q:i===8?14:0;
  return [...po(id,q-received,'甲有限公司',codes[i],'未关闭',done?'业务关闭':'正常','国内事业部','甲',q,received),'正常'];
 });
 const f=[...[1,2,7].map(i=>cancelled(p[i])),fu(id,15,'甲',codes[0]),fu(id,10,'甲',codes[3]),fu(id,1,'甲',codes[8])];
 const compare=rows=>build([],f,{purchase:makeBook([...ph,'业务终止'],rows)});
 const before=compare(p),after=compare(p.map((row,i)=>[2,3,8].includes(i+1)?[...row.slice(0,-1),'业务终止']:row));
 assert.deepEqual([...before.summary.find(r=>r.at(-3).includes('整单方案')).at(-3).matchAll(/采购订单内第(\d+)行/g)].map(m=>+m[1]),[2,3,8]);
 for(const key of ['summary','detail','orderDetail']){
  for(const result of [before,after]){
   const notes=result[key].map(r=>r.at(-3)).join('\n');
   assert.match(notes,/变更单第1行.*20(?:→|改为)15/);
   assert.match(notes,/变更单第2行.*30(?:→|改为)10/);
   assert.doesNotMatch(notes,/变更单第4行/);
  }
 }
});

test('同单跨 OA 净调增都使用终止后的位置，待核实的行保留占位',()=>{
 const line=(code,q,done=0)=>po('CGDD1',q,'甲有限公司',code,'未关闭','正常','国内事业部','甲',10,done,oaA);
 // 错误组倒序选中第二行后发现首行数量冲突，整组都不能视为已终止。
 const p=[line('停',10),line('错',9),line('错',10),purchaseLine(0,oaA,5),purchaseLine(40,oaB,15)];
 const r=build(p,[cancelled(p[0]),cancelled(p[1]),fulfillmentLine(5),fulfillmentLine(40,oaB)]);
 assert.match(actions(r),/采购订单内第1行.*行终止/);
 assert.match(actions(r),/变更单第1行，源表Sheet1 第3行请核实/);
 assert.match(r.orderDetail.find(row=>row[ORDER.金蝶OA备货号]===oaB).at(-3),/变更单第3行.*由55调整到60/);
 assert.match(r.summary.map(row=>row.at(-3)).join('\n'),/变更单第3行.*55→60，剩余45/);
 assert.doesNotMatch(actions(r),/采购订单内第[23]行|变更单第4行/);
});

test('CGDD013508 终止明细按全部25行定位，已终止和业务关闭行占位，变更行另行编号',()=>{
 const id='CGDD013508',targets=new Map([[12,'1007010370'],[13,'1007010371'],[14,'1007010368'],[15,'1007010372'],[23,'1007010373'],[24,'1007010800'],[25,'1007010458']]);
 const p=[],f=[];
 for(let n=1;n<=25;n++){
  const terminated=[1,4,10,11,16].includes(n),closed=n===22;
  const code=targets.get(n)||'P'+n;
  const qty=closed?0:5;
  p.push([...po(id,qty,'甲有限公司',code,'未关闭',closed?'业务关闭':'正常','国内事业部','甲',10,10-qty),terminated?'业务终止':'正常']);
  if(!terminated&&!closed)f.push(fu(id,targets.has(n)?0:n===21?3:qty,'甲',code));
 }
 const r=build([],f,{purchase:makeBook([...ph,'业务终止'],p)});
 const expected=[...targets.keys()];
 for(const rows of [r.summary,r.detail]){
  const plan=rows.map(row=>row.at(-3)).find(text=>text.includes('整单方案'));
  assert.deepEqual([...plan.matchAll(/采购订单内第(\d+)行/g)].map(m=>+m[1]),expected);
  assert.match(plan,/变更单第12行/);
 }
 for(const [n,code] of targets)assert.deepEqual(r.orderDetail.find(row=>row[ORDER.物料编码]===code).at(-3).match(/采购订单内第\d+行/g),['采购订单内第'+n+'行']);
 assert.match(r.orderDetail.find(row=>row[ORDER.物料编码]==='P21').at(-3),/变更单第12行/);
});

test('CGDD012208 汇总整单关闭，明细的行终止位置包含前面所有业务关闭行',()=>{
 const id='CGDD012208',code='1002010111';
 const line=(owner,q,received)=>po(id,q-received,'甲有限公司',code,'未关闭','正常','国内事业部',owner,q,received,'/');
 const hidden=()=>po(id,'','甲有限公司','其他','未关闭','业务关闭','国内事业部','甲',10,10,'/');
 const result=build([...Array.from({length:6},hidden),line('王鑫',30,''),...Array.from({length:12},hidden),line('王鑫',30,''),...Array.from({length:6},hidden),line('薛文乐',150,130)],[fu(id,0,'甲',code,'国内事业部','国内事业部','王鑫',0,'/')]);
 assert.equal(result.summary.length,1);
 const row=result.summary[0],note=row.at(-3);
 assert.equal(row[SUM.金蝶剩余入库数量],80);
 assert.equal(note,'1. 【CGDD012208】建议整单关闭（整单剩余入库80件，3行拟终止合计80件）');
 assert.match(row.at(-1),/Sheet1｜第8、21、28行/);
 for(const rows of [result.detail,result.orderDetail]){
  const text=rows.map(r=>r.at(-3)).join('\n');
  assert.deepEqual(text.match(/采购订单内第\d+行/g),['采购订单内第7行','采购订单内第20行','采购订单内第27行']);
  assert.equal(text.match(/行终止（剩余30→0）/g).length,2);
  assert.match(text,/采购订单内第27行（累计入库130），原采购数量150，行终止（剩余20→0）/);
  assert.doesNotMatch(text,/Sheet1|整单关闭|变更单|改为130/);
 }
});

test('CGDD010872 其余13行均已入库且业务关闭，只需关闭整单余量25件',()=>{
 const line=(code,q,received)=>po('CGDD010872',q===received?'':q-received,'甲有限公司',code,'未关闭',q===received?'业务关闭':'正常','国内事业部','运营甲',q,received);
 const p=Array.from({length:14},(_,i)=>line(String(1002010136+i),80,i===4?55:80));
 const r=build(p,[cancelled(p[4])]);
 assert.deepEqual(r.summary.map(row=>row.at(-3)).filter(Boolean),['1. 【CGDD010872】建议整单关闭（整单剩余入库25件，1行拟终止合计25件）']);
 for(const rows of [r.detail,r.orderDetail]){
  const note=rows.find(row=>row.includes('1002010140')).at(-3);
  assert.match(note,/采购订单内第5行（累计入库55），原采购数量80，行终止（剩余25→0）/);
  assert.doesNotMatch(note,/变更单|改为55|剩余入库空/);
 }
});

test('1002010117 采购50已入库35，另有未变更的在途物料时只终止剩余15件',()=>{
 const id='CGDD013745';
 const r=build([po(id,15,'甲有限公司','1002010117','未关闭','正常','国内事业部','薛文乐',50,35),po(id,5)],[fu(id,5),fu(id,0,'甲','1002010117')]);
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  const action=rows.find(row=>row.includes('1002010117')).at(-3);
  assert.match(action,/采购订单内第1行.*累计入库35.*原采购数量50，行终止（剩余15→0）/);
  assert.doesNotMatch(action,/变更单|整单关闭|50→35|50改为35/);
 }
});

test('同单先按原单行号列出终止，再按变更单行号排列，不按物料或调增调减分组',()=>{
 const p=[],f=[];
 for(const [code,q,need] of [
  ['A',15,20],['Z',20,0],['B',15,5],['D',10,5],['Y',25,0],
  ['C',10,0],['X',20,0],['E',20,5],['F',15,5],['W',50,30]
 ]){
  const oa='MDST-WCBH20261227'+String(p.length+1).padStart(3,'0');
  p.push(po('CGDD1',q,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',q,0,oa));
  f.push(fu('CGDD1',need,'甲',code,'国内事业部','国内事业部','运营甲',0,oa));
 }
 const out=build(p,f),notes=out.summary.map(r=>r.at(-3)).filter(Boolean);
 assert.equal(notes.length,1);
 const lines=notes[0].split('\n').slice(1);
 assert.deepEqual(lines.map(line=>line.match(/· (?:变更单|采购订单内)第\d+行｜(\w+)｜/)[1]+line.match(/(?:调整|剩余)(\d+→\d+)/)[1]),[
  'Z20→0','Y25→0','C10→0','X20→0','A15→20','B15→5','D10→5','E20→5','F15→5','W50→30'
 ]);
 assert.equal(C.summaryAction(out.summaryLayout.findLast(Boolean).parts,new Set()),notes[0]);
 assert.deepEqual(lines.map(s=>Number(s.match(/(?:变更单|采购订单内)第(\d+)行/)[1])),[2,5,6,7,1,2,3,4,5,6]);
 assert.equal(new Set(lines.map(s=>s.split('｜')[2])).size,p.length);
});

test('同单建议中的变更行按数字升序，未调整的在途行保留行号，三张表一致',()=>{
 const id='CGDD013707',p=[],f=[];
 for(let i=1;i<=13;i++){
  const code=String(1007010600-i);
  p.push(po(id,20,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',20,0));
  f.push(fu(id,i===3?0:[1,7,11,13].includes(i)?10:20,'甲',code));
 }
 const result=build(p,f);
 for(const rows of [result.summary,result.detail,result.orderDetail]){
  const text=rows.find(row=>row.at(-3).includes('整单方案')).at(-3);
  assert.deepEqual([...text.matchAll(/(采购订单内|变更单)第\d+行/g)].map(m=>m[0]),
   ['采购订单内第3行','变更单第1行','变更单第6行','变更单第10行','变更单第12行']);
 }
});

test('同一金蝶订单的多种核对结果相邻，物料顺序、整单建议和检索信息同步',()=>{
 const a='CGDD013707',b='CGDD013708';
 const parts=[[a,'001',4],[b,'002',4],[a,'003',2],[b,'004',5],[a,'005',5]];
 const r=build(parts.map(([id,code])=>po(id,5,'甲有限公司',code)),parts.map(([id,code,n])=>fu(id,n,'甲',code)));
 for(const [rows,extra,id,code,expected] of [
  [r.summary,r.summarySearch,SUM.金蝶订单号,SUM.物料编码,['001','003','005','002','004']],
  [r.detail,r.detailSearch,DIFF.金蝶订单号,DIFF.物料编码,['001','003','002']],
  [r.orderDetail,r.orderDetailSearch,ORDER.单据编号,ORDER.物料编码,['001','003','005','002','004']]
 ]){
  assert.deepEqual(rows.map(row=>row[code]),expected);
  assert.equal(extra.length,rows.length);
  assert.deepEqual(rows.map(row=>row[id]),expected.map(c=>parts.find(p=>p[1]===c)[0]));
 }
 assert.deepEqual(r.summaryRecords.map(s=>s.code),r.summary.map(row=>row[SUM.物料编码]));
 assert.equal(r.summary.filter(row=>row.at(-3).includes('【'+a+'】整单方案')).length,1);
 const filtered=r.summaryLayout[1];
 assert.match(C.summaryAction(filtered.parts,new Set()),/【CGDD013707】整单方案/);
 assert.match(filtered.search,/003/);
});

test('多单按完整组合相邻，单号相交不拆并，空号各自保留，订单明细按实际单号排列',()=>{
 const a='CGDD1',b='CGDD2',items=[['001',[a,b]],['002',[a]],['003',[b,a]],['004',[b]],['005',[]],['006',[]]];
 const r=build(items.flatMap(([code,ids])=>ids.map(id=>po(id,5,'甲有限公司',code))),
  items.map(([code,ids])=>fu(ids.join('+'),3,'甲',code)));
 for(const [rows,id,code] of [[r.summary,SUM.金蝶订单号,SUM.物料编码],[r.detail,DIFF.金蝶订单号,DIFF.物料编码]]){
  assert.deepEqual(rows.filter(row=>row[id]).map(row=>row[id]),[a+'\n'+b,a+'\n'+b,a,b]);
  assert.deepEqual(rows.filter(row=>row[id]).map(row=>row[code]),['001','003','002','004']);
  assert.deepEqual(rows.filter(row=>!row[id]).map(row=>row[code]),['005','006']);
  assert.equal(rows.findIndex(row=>row[code]==='003'),rows.findIndex(row=>row[code]==='001')+1);
 }
 assert.deepEqual(r.orderDetail.map(row=>row[ORDER.单据编号]),[a,a,a,b,b,b]);
 assert.deepEqual(r.purchaseRows.map(row=>row.rawOrder),[a,b,a,b,a,b]);
});

test('CGDD010875 数量一致时汇总只提示履约删留单号，同单其他物料仍提示行终止',()=>{
 const old='CGDD010849',live='CGDD010875',codes=['1007010268','1007010269','1007010272'];
 const p=codes.flatMap(code=>[
  po(old,'','甲有限公司',code,'未关闭','业务关闭','国内事业部','运营甲',10,10),
  po(live,10,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',20,10)
 ]);
 p.push(po(live,20,'甲有限公司','1007010112','未关闭','正常','国内事业部','运营甲',20,0));
 const r=build(p,[...codes.map(code=>fu(live+'+'+old,10,'甲',code)),cancelled(p.at(-1))]);
 for(const code of codes){
  const row=r.summary.find(row=>row[SUM.物料编码]===code);
  assert.deepEqual(row.slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1),[10,10,0,'','1. 删除采购订单号：'+old+'\n2. 保留采购订单号：'+live]);
  assert.equal(r.detail.find(x=>x[DIFF.物料编码]===code).at(-3),'');
  assert.equal(r.orderDetail.find(x=>x[ORDER.物料编码]===code&&x[ORDER.单据编号]===live).at(-3),'');
 }
 assert.equal(r.summary.filter(row=>row.at(-3)).length,1);
 assert.match(r.summary.find(row=>row[SUM.物料编码]==='1007010112').at(-3),/采购订单内第4行.*行终止（剩余20→0）/);
});

test('同物料跨订单调增或调减，金蝶建议只列变动单，未变和空余额单不继承其他单的操作',()=>{
 const a='CGDD1',b='CGDD2',c='CGDD3';
 const p=[po(a,5),po(b,5),po(c,'')];
 for(const [qty,changed,kept] of [[8,a,b],[12,b,a]]){
  const r=build(p,[fu([a,b,c].join('+'),qty)]);
  assert.deepEqual(r.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,qty,qty-10]);
  for(const rows of [r.summary,r.detail,r.orderDetail]){
   const notes=rows.map(row=>row.at(-3)).filter(Boolean);
   assert.equal(notes.length,1);
   assert.ok(notes[0].includes(changed));
   assert.ok(!notes[0].includes(kept)&&!notes[0].includes(c));
   assert.doesNotMatch(notes[0],/不处理|保持不变|履约一致|保留原单不动/);
  }
  for(const id of [kept,c])assert.equal(r.orderDetail.find(row=>row[ORDER.单据编号]===id).at(-3),'');
  assert.match(r.summary[0].at(-2),/删除采购订单号：CGDD3/);
 }
});

test('同组多张订单无论合计是否一致，都省略无需操作的空余额说明',()=>{
 const old='CGDD013588',live='CGDD016028',closed='CGDD014182',a='1015010131',b='1015010135';
 const p=[po(old,'','甲有限公司',a),po(old,'','甲有限公司',b),po(live,5,'甲有限公司',a),po(closed,0,'甲有限公司',a,'已关闭')];
 const row=q=>build(p,[fu(old+'+'+closed,q,'甲',a),fu(old,0,'甲',b),fu(live,5,'甲',a)]).summary[0];
 assert.deepEqual(row(0).slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1),[5,5,0,'','']);
 assert.equal(row(5).at(-3),'');
});

test('多单数量相等时保留补OA、关闭建议，金蝶剩余全空时不提示无操作的物料',()=>{
 const closed=po('CGDD1',0,'甲有限公司','001','已关闭','业务关闭','国内事业部','运营甲',10,10);
 const blank=po('CGDD2','','甲有限公司','001','未关闭','业务关闭','国内事业部','运营甲',10,10);
 const live=po('CGDD3',5);
 const f=[fu('CGDD1+CGDD2+CGDD3')];
 assert.equal(build([closed,blank,live.with(1,'')],f).summary[0].at(-3),'');
 const needsOa=build([closed.with(1,''),blank.with(1,''),live.with(1,'')],f).summary[0];
 assert.match(needsOa.at(-3),/^1\. 金蝶补充信息：.*CGDD3/);
 assert.doesNotMatch(needsOa.at(-3),/不处理/);
 assert.match(needsOa.at(-2),/保留采购订单号：CGDD3/);
 const needsClose=build([closed,blank.with(8,0).with(10,'正常'),live],f).summary[0];
 assert.match(needsClose.at(-3),/建议金蝶关闭/);
 assert.doesNotMatch(needsClose.at(-3),/不处理/);
 const unknown=build([blank.with(7,5)],[fu('CGDD2')]).summary[0];
 assert.equal(unknown[SUM.金蝶剩余入库数量],null);
 assert.equal(unknown.at(-3),'');
});

test('CGDD013071 长单的33条行终止排在4条变更之前，每条操作独占一行',()=>{
 const p=[],f=[];
 for(let i=0;i<37;i++){
  const sample=i===26||i===33;
  const code=sample?'1002010115':String(1002010200+i),qty=sample?150:35;
  const received=sample?(i===26?110:120):i<21?0:25;
  p.push(po('CGDD013071',qty-received,'甲有限公司',code,'未关闭','正常','国内事业部','甲',qty,received,oaA));
  f.push(fu('CGDD013071',[32,34,35,36].includes(i)?5:0,'甲',code));
 }
 const result=build(p,f),notes=result.summary.map(r=>r.at(-3)).filter(Boolean);
 assert.equal(notes.length,1);
 assert.match(notes[0],/33条行终止，另4条下推金蝶变更单/);
 assert.match(notes[0],/采购订单内第27行｜1002010115｜150｜110｜40｜行终止（剩余40→0）/);
 assert.match(notes[0],/采购订单内第34行｜1002010115｜150｜120｜30｜行终止（剩余30→0）/);
 assert.doesNotMatch(actions(result),/150(?:→|改为)(?:110|120)/);
 const lines=notes[0].split('\n').slice(1);
 assert.equal(lines.length,37);
 assert.ok(lines.slice(0,33).every(l=>l.includes('行终止（剩余')));
 assert.ok(lines.slice(33).every((l,i)=>l.trim().startsWith(`· 变更单第${i+1}行｜`)&&l.endsWith('35→30')));
 assert.doesNotMatch(notes[0],/  \/  /);
 assert.equal(result.orderDetail.length,37);
});

test('CGDD013508 汇总仅一格列出同单各 OA 的逐行变更，明细表仍能逐条核实',()=>{
 const id='CGDD013508';
 const line=(code,oa,qty,received=0)=>po(id,qty-received,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',qty,received,oa);
 const p=[line('1007010341',oaA,300),line('1007010341',oaB,300),line('1007010368',oaB,200,100),
  line('1007010343',oaA,300),line('1007010343',oaA,300)];
 const r=build(p,[cancelled(p[0]),cancelled(p[1]),cancelled(p[3]),fu(id,5,'甲','1007010368','国内事业部','国内事业部','运营甲',0,oaB)]);
 assert.equal(r.summary.length,3);
 const notes=r.summary.map(row=>row.at(-3)).filter(Boolean);
 assert.equal(notes.length,1);
 assert.match(notes[0],/【CGDD013508】.*下推金蝶变更单/);
 assert.doesNotMatch(notes[0],/合并调整/);
 const lines=notes[0].split('\n').slice(1);
 assert.equal(lines.length,p.length);
 assert.doesNotMatch(notes[0],/Sheet1/);
 for(const [iRow,source] of p.entries()){
  const ref=(iRow===2?'变更单第1行':`采购订单内第${iRow+1}行`)+`｜${source[5]}｜${source[1]}｜${source[3]}｜采购${source[6]}｜已入库${source[7]}｜剩余入库${source[8]}｜`+
   (iRow===2?'调整200→105，剩余5':'行终止（剩余300→0）');
  const i=lines.findIndex(l=>l.includes(ref));
  assert.notEqual(i,-1,ref);
  lines.splice(i,1);
 }
 assert.equal(r.detail.filter(row=>row.at(-3)).length,4);
 assert.equal(r.orderDetail.filter(row=>row.at(-3)).length,5);
 assert.deepEqual(r.summary.map(row=>row.at(-3)),r.summaryRecords.map(rec=>rec.action));
 const shown=new Set();
 const visible=r.summaryLayout.slice(1).map(l=>C.summaryAction(l.parts,shown));
 assert.deepEqual(visible,[notes[0],'']);
 assert.equal(r.summaryLayout.filter(l=>l.search.includes('1007010368')).length,1);
 assert.equal(r.summary[0].at(-3),notes[0]);
});

test('长单汇总的每个采购原行只列一次，独立的数量异常仍在原物料上提示',()=>{
 const p=Array.from({length:35},(_,i)=>po('CGDD1',5,'甲有限公司',String(1007010000+i)));
 p.push(po('CGDD1',5,'甲有限公司','998','未关闭','正常','国内事业部','运营甲',5,3,oaB));
 const result=build(p,p.map(cancelled));
 const notes=result.summary.map(r=>r.at(-3)).filter(Boolean);
 assert.equal(notes.length,2);
 const grouped=notes.find(t=>t.includes('35条明细'));
 assert.ok(grouped);
 assert.match(grouped,/操作行号｜物料编码｜采购数量｜已入库数量｜剩余入库数量｜操作/);
 assert.equal(grouped.match(/行终止（剩余5→0）/g).length,35);
 for(let i=0;i<35;i++)assert.ok(grouped.includes(`采购订单内第${i+1}行｜${p[i][5]}｜10｜5｜5｜行终止（剩余5→0）`));
 assert.doesNotMatch(grouped,/Sheet1/);
 assert.match(result.summary.find(r=>r[SUM.物料编码]==='998').at(-3),/第37行.*核实/);
});

test('同单同物料不同OA按四项合计，数量一致且编号相交无需反向调整',()=>{
 const r=build([purchaseLine(3),purchaseLine(7,oaB)],[fulfillmentLine(7),fulfillmentLine(3,oaB)]);
 assert.deepEqual(r.summary.map(row=>[row[SUM.OA备货流程号],row[SUM.金蝶剩余入库数量],row[SUM.履约未交付数量],row[SUM.差额]]),[[oaA+'\n'+oaB,10,10,0]]);
 assert.equal(r.detail.length,0);
 assert.equal(r.orderDetail.length,2);
 assert.equal(r.summary[0][0],'一致');
 assert.equal(r.summary[0].at(-3),'');
 assert.equal(r.summary[0].at(-2),'');
 assert.deepEqual(r.orderDetail.map(row=>row[ORDER.剩余入库数量]).sort(),[3,7]);
 assert.ok(r.orderDetail.every(row=>row.at(-3)===''&&row.at(-2)===''));
 assert.doesNotMatch(actions(r),/调增|调减|变更|终止|采购订单|补填|校准/);
 const same=build([purchaseLine(3),purchaseLine(7,oaB)],[fulfillmentLine(2),fulfillmentLine(1),fulfillmentLine(7,oaB)]);
 assert.equal(same.detail.length,0);
 assert.deepEqual(same.summary.map(row=>row.slice(SUM.金蝶剩余入库数量,SUM.差额+1)),[[10,10,0]]);
});

test('同单多行按采购来源给出变更，两个同单物料不共用合计数量，订单明细只提示本行',()=>{
 const line=(code,q,received,left)=>po('CGDD014269',left,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',q,received);
 const p=[line('2809010022',95,57,38),line('2809010023',95,57,38),line('2809010022',10,'',10),line('2809010023',10,0,10)];
 const out=build(p,[cancelled(p[0]),cancelled(p[1])]);
 assert.doesNotMatch(actions(out),/原采购数量105|合并调整/);
 assert.match(out.summary[0].at(-3),/建议整单关闭.*4行拟终止合计96件/);
 assert.equal(out.summary[1].at(-3),'');
 for(const [i,code] of ['2809010022','2809010023'].entries()){
   const note=out.detail.find(r=>r.includes(code)).at(-3);
   assert.match(note,new RegExp('采购订单内第'+(i+1)+'行.*累计入库57.*原采购数量95，行终止（剩余38→0）'));
   assert.match(note,new RegExp('采购订单内第'+(i+3)+'行.*原采购数量10，行终止（剩余10→0）'));
 }
 for(const r of out.orderDetail){
  const row=r.at(-1).match(/采购订单表｜Sheet1｜第(\d+)行/)[1];
  assert.deepEqual(r.at(-3).match(/采购订单内第\d+行/g),['采购订单内第'+(row-1)+'行']);
  assert.match(r.at(-3),r[ORDER.采购数量]===95?/95，行终止（剩余38→0）/:/10，行终止（剩余10→0）/);
 }
});

test('重复采购行下限不明或采购、入库与剩余冲突时仅提示核实，不给出不安全的变更及删单建议',()=>{
 for(const [order,received,rem] of [[100,85,30],[100,101,5],[10,-1,11],[10,'不详',10],[10,'',5],['',3,2]]){
  const bad=po('CGDD1',rem,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',order,received);
  for(const lines of [[bad],[bad,purchaseLine(10)]]){
   const out=build([...lines,po('CGDD2',4,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',4,0)],[fulfillmentLine(4,oaA,'CGDD1+CGDD2')]);
   for(const rows of [out.summary,out.detail,out.orderDetail]){
    const advice=rows.filter(r=>r.join(' ').includes('CGDD1')).map(r=>r.slice(-3,-1).join(' ')).join('\n');
    assert.match(advice,/Sheet1 第2行.*核实/);
    assert.doesNotMatch(advice,/行终止|原采购数量.*改为|删除采购订单号：CGDD1/);
   }
  }
 }
});

test('采购100已入库50，每行最多减50，剩余归零时终止剩余量，已入库保持不变',()=>{
 for(const need of [0,1,20,49]){
  const out=build([purchaseLine(50,oaA,50)],[fulfillmentLine(need)]);
  assert.equal(out.orderDetail[0][ORDER.需调整差额],need-50);
  for(const rows of [out.summary,out.detail,out.orderDetail]){
   if(!need){
    assert.match(rows[0].at(-3),rows===out.summary?/整单关闭.*50件/:/累计入库50.*行终止（剩余50→0）/);
    assert.doesNotMatch(rows[0].at(-3),/改为50|变更单/);
    continue;
   }
   assert.ok(rows[0].at(-3).includes(`原采购数量100改为${50+need}，剩余入库数量为${need}`));
   assert.doesNotMatch(rows[0].at(-3),/行终止|整单关闭/);
  }
 }
});

test('待核实换单的两行各剩50，不把整组差额-100当作每行的调减量',()=>{
 const old=po('CGDD1',0,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',100,100);
 const live=po('CGDD2',50,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',100,50);
 const out=build([old,live,live],[fulfillmentLine(100),fulfillmentLine(0,oaA,'CGDD2')]);
 assert.deepEqual(out.orderDetail.map(r=>r[ORDER.需调整差额]),[null,null]);
 assert.match(actions(out),/请核实金蝶采购单号CGDD2/);
 assert.doesNotMatch(actions(out),/改为0|行终止|下推金蝶变更单/);
});

test('同组已全部入库的单据不分担调减，也不提示采购数量调到0',()=>{
 for(const balance of ['',0]){
  const full=po('CGDD2',balance,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',100,100);
  const out=build([purchaseLine(50,oaA,50),full],[fulfillmentLine(5,oaA,'CGDD1+CGDD2')]);
  assert.deepEqual(out.orderDetail.map(r=>r[ORDER.需调整差额]),[-45,null]);
  assert.match(actions(out),/原采购数量100改为55/);
  assert.doesNotMatch(actions(out),/调整到0|行终止/);
 }
});

test('大数舍入后仍不能调减超过本行剩余量，正常小数差额可用',()=>{
 const conflict=po('CGDD1',1,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',1000000000000004,1000000000000000);
 const out=build([conflict],[fulfillmentLine(0)]);
 assert.equal(out.orderDetail[0][ORDER.需调整差额],null);
 assert.match(actions(out),/请核实采购数量/);
 const decimal=build([purchaseLine(0.1,oaA,99.8)],[fulfillmentLine(0)]);
 assert.equal(decimal.orderDetail[0][ORDER.需调整差额],-0.1);
 assert.match(actions(decimal),/累计入库99\.8.*行终止（剩余0\.1→0）/);
});

test('CGDD012004 同物料逐行调减，累计入库为下限，调增落在末条在途行，已入完行不承接',()=>{
 const id='CGDD012004',code='1007010526';
 const poRow=(q,received)=>po(id,q,'甲有限公司',code,'未关闭','正常','国内事业部','运营甲',100,received);
 const data=[poRow(50,50),poRow(70,30),poRow('',100)];
 const change=qty=>build(data,[fu(id,qty,'甲',code)]);
 const cut=change(10);
 assert.match(cut.summary[0].at(-3),/采购100｜已入库50｜剩余入库50｜调整100→60，剩余10/);
 assert.match(cut.summary[0].at(-3),/采购100｜已入库30｜剩余入库70｜行终止（剩余70→0）/);
 assert.match(cut.detail[0].at(-3),/变更单第1行.*累计入库50.*100改为60，剩余入库数量为10/);
 assert.match(cut.detail[0].at(-3),/采购订单内第2行.*累计入库30.*100，行终止（剩余70→0）/);
 for(const r of [cut.summary[0],cut.detail[0]]){
  assert.doesNotMatch(r.at(-3),/原采购数量200|第4行|100改为30|100→30/);
  assert.doesNotMatch(r.at(-2),/删除/);
 }
 assert.deepEqual(cut.orderDetail.map(r=>r[ORDER.需调整差额]),[-40,-70,null]);
 assert.doesNotMatch(cut.orderDetail[0].at(-3),/第2行|行终止/);
 assert.doesNotMatch(cut.orderDetail[1].at(-3),/变更单第1行/);
 const add=change(135);
 assert.match(add.summary[0].at(-3),/采购100｜已入库30｜剩余入库70｜调整100→115，剩余85/);
 assert.match(add.detail[0].at(-3),/变更单第2行.*由100调整到115/);
 assert.deepEqual(add.orderDetail.map(r=>r[ORDER.需调整差额]),[null,15,null]);
 assert.equal(add.orderDetail[0].at(-3),'');
 assert.equal(add.orderDetail[2].at(-3),'');
 for(const qty of [0,1,49,50,51,70,100,119,121,240]){
  const res=change(qty);
  let target=0;
  for(const r of res.orderDetail){
   const next=r[ORDER.采购数量]+(r[ORDER.需调整差额]??0);
   assert.ok(next>=r[ORDER.累计入库数量]);
   target+=next-r[ORDER.累计入库数量];
  }
  assert.equal(target,qty);
 }
});

test('调减优先未入库行，同类从后向前，调增仍取最后一条在途行',()=>{
 const unreceived=purchaseLine(20);
 unreceived[7]='';
 const rows=[purchaseLine(10),purchaseLine(30,oaA,20),unreceived,purchaseLine(40,oaA,15)];
 const adjust=qty=>build(rows,[fulfillmentLine(qty)]).orderDetail.map(r=>r[ORDER.需调整差额]);
 assert.deepEqual(adjust(85),[null,null,-15,null]);
 assert.deepEqual(adjust(65),[-10,null,-20,-5]);
 assert.deepEqual(adjust(5),[-10,-25,-20,-40]);
 assert.deepEqual(adjust(110),[null,null,null,10]);
});

test('多张采购单关联同一履约需求时，逐行差额不重复计入其他订单',()=>{
 const rows=[purchaseLine(20),purchaseLine(30,oaA,10),po('CGDD2',40,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',45,5)];
 const adjust=qty=>build(rows,[fulfillmentLine(qty,oaA,'CGDD1+CGDD2')]).orderDetail.map(r=>r[ORDER.需调整差额]);
 assert.deepEqual(adjust(70),[-20,null,null]);
 assert.deepEqual(adjust(35),[-20,-30,-5]);
 assert.deepEqual(adjust(100),[null,null,10]);
});

test('CGDD013768 变更单第2行须区分累计入库与关联数量，仅对调减行提醒',()=>{
 const id='CGDD013768',code='1002010116';
 const p=[po(id,99,'甲有限公司','1002010115','未关闭','正常','国内事业部','甲',100,1),
  po(id,98,'甲有限公司',code,'未关闭','正常','国内事业部','甲',99,1)];
 const out=build(p,[fu(id,99,'甲','1002010115'),fu(id,5,'甲',code)]);
 for(const rows of [out.summary,out.detail,out.orderDetail]){
  const note=rows.find(r=>r.includes(code)).at(-3);
  assert.match(note,/变更单第2行.*先核实关联数量≤6.*原采购数量99改为6，剩余入库数量为5/);
 }
 const both=build(p,[fu(id,105,'甲','1002010115'),fu(id,5,'甲',code)]);
 const note=both.summary.find(r=>r.at(-3)).at(-3);
 assert.match(note,/第2行.*1002010116.*99→6.*先核实关联数量≤6/);
 assert.equal(note.match(/核实关联数量/g).length,1);
 const cancel=build(p,[fu(id,99,'甲','1002010115'),fu(id,0,'甲',code)]);
 assert.match(actions(cancel),/行终止（剩余98→0）/);
 assert.doesNotMatch(actions(cancel),/核实关联数量|99改为1/);
});

test('累计入库公式错误不能当成未入库，同物料四项汇总后也不能据此调整',()=>{
 const purchase=source([purchaseLine(10),purchaseLine(20),purchaseLine(7,oaB,5)],'po');
 purchase.book.Sheets.Sheet1.H2={t:'e',v:23,w:'#REF!'};
 const out=build([], [fulfillmentLine(0),fulfillmentLine(2,oaB)],{purchase});
 assert.equal(out.summary.length,1);
 const issue=out.summary[0];
 assert.deepEqual(issue.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[37,2,-35]);
 assert.match(issue.at(-3),/第2行.*核实.*累计入库/);
 assert.doesNotMatch(actions(out),/行终止|改为|调整到|整单关闭/);
});

test('同单同物料按合计差额调整一行，保留已入库量，原单和 OA 匹配均适用',()=>{
 for(const id of ['','CGDD1'])for(const received of [0,2]){
  const p=[purchaseLine(3,oaA,received),purchaseLine(7,oaB)];
  for(const [a,b] of [[4,5],[3,6],[0,9],[6,5],[0,0]]){
   const f=[fulfillmentLine(a,oaA,id),fulfillmentLine(b,oaB,id)];
   const out=build(p,f),rev=build([...p].reverse(),[...f].reverse());
   for(const res of [out,rev]){
    const total=a+b;
    assert.equal(res.summary.length,1);
    const row=res.summary[0],note=row.at(-3);
    assert.deepEqual(row.slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,total,total-10]);
    assert.doesNotMatch(note,/合并调整/);
    if(total===0){
     assert.match(note,/建议整单关闭.*2行拟终止合计10件/);
     continue;
    }
    if(!id&&total>10){
     assert.match(note,/新建采购订单数量1件/);
     assert.doesNotMatch(note,/变更单|调增/);
     continue;
    }
    // 调减优先未入库，调增优先最后一行。只调整净差额，不按不同 OA 反向调整两次。
    const useB=res===out||total<10&&received>0;
    const before=useB?7:3+received,after=before+total-10;
    assert.equal(note.match(/变更单第\d+行/g)?.length,1,note);
    assert.ok(note.includes('变更单第'+(res===rev&&useB?1:2)+'行'),note);
    assert.ok(note.includes(before+'→'+after),note);
    assert.ok(note.includes('剩余'+(after-(useB?0:received))),note);
   }
  }
 }
});

test('三张核对表均先列金蝶补充信息，整单方案与物料子项保持相邻',()=>{
 const id='CGDD010631',oa='MDST-WCBH20260309002+MDST-WCBH20260311006';
 const demand=[
  fu(id,20,'甲','1015010059','国内事业部','国内事业部','甲',40,oa),
  fu(id,50,'甲','1015010060','国内事业部','国内事业部','甲',0,oa)
 ];
 const r=build([
  po(id,120,'甲有限公司','1015010059','未关闭','业务关闭','国内事业部','甲',160,40,''),
  po(id,50,'甲有限公司','1015010060','未关闭','正常','国内事业部','甲',50,0,'')
 ],demand,{fulfillment:withStages(demand,[[0,0,0,60],[0,0,0,50]])});
 const first='1. 金蝶补充信息：金蝶缺OA号（采购订单号：CGDD010631，履约运营OA：MDST-WCBH20260309002＋MDST-WCBH20260311006，请核实对应的备货OA号后补填）';
 const expected=[first,'2. 【CGDD010631】整单方案：下推金蝶变更单',
  '   · 1015010059（本行）：业务关闭行（请先取消业务关闭再核对行号），先核实关联数量≤60，再将原采购数量160改为60，剩余入库数量为20'
 ].join('\n');
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  const row=rows.find(row=>row.includes('1015010059'));
  assert.equal(row.at(-3),expected);
  assert.equal(row.at(-2),'');
  assert.equal(rows.find(row=>row.includes('1015010060')).at(-3),'1. 金蝶补充信息：与物料编码1015010059同时调整');
 }
});

test('CGDD010640 只给需调量的物料写金蝶动作，数量一致的物料保留履约补号提示',()=>{
 const id='CGDD010640',oa='MDST-WCBH20260311005';
 const order=(code,q,received,biz='正常')=>po(id,q,'甲有限公司',code,'未关闭',biz,'国内事业部','甲',Number(q)+received,received,oa);
 const demand=(code,q)=>fu(id,q,'甲',code,'国内事业部','国内事业部','甲',0,'');
 const r=build([order('1015010034',100,264),order('1015010034','',40,'业务关闭'),order('1015010026',25,5),order('1015010139',49,1)],
  [demand('1015010034',0),demand('1015010026',25),demand('1015010139',49)]);
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  const plan=rows.find(row=>row.includes('1015010034')).at(-3);
  assert.match(plan,rows===r.summary?/采购364｜已入库264｜剩余入库100｜行终止（剩余100→0）/:/原采购数量364，行终止（剩余100→0）/);
  assert.doesNotMatch(plan,/需先取消|变更单|1015010026|1015010139/);
  for(const code of ['1015010026','1015010139']){
   const row=rows.find(row=>row.includes(code));
   assert.equal(row.at(-3),'');
   assert.equal(row.at(-2),'1. '+id+'-'+code+'-补充OA号：'+oa);
  }
 }
});

test('三张核对表先列金蝶补充信息，再列行终止，同单多个终止物料保留原顺序',()=>{
 const id='CGDD010631',oa='MDST-WCBH20260309002';
 const order=(code,q,received)=>po(id,q,'甲有限公司',code,'未关闭','正常','国内事业部','甲',q+received,received,'');
 const demand=(code,q)=>fu(id,q,'甲',code,'国内事业部','国内事业部','甲',0,oa);
 const r=build([order('001',120,40),order('002',5,0),order('003',10,0)],[demand('001',20),demand('002',0),demand('003',0)]);
 const expected=[
  '1. 金蝶补充信息：金蝶缺OA号（采购订单号：CGDD010631，履约运营OA：MDST-WCBH20260309002，建议金蝶补填）',
  '2. 【CGDD010631】整单方案：2条行终止，另1条下推金蝶变更单',
  '   · 002（同单）：采购订单内第2行（累计入库0），原采购数量5，行终止（剩余5→0）',
  '   · 003（同单）：采购订单内第3行（累计入库0），原采购数量10，行终止（剩余10→0）',
  '   · 001（本行）：变更单第1行，先核实关联数量≤60，再将原采购数量160改为60，剩余入库数量为20'
 ].join('\n');
 const summary=r.summary.find(row=>row.includes('001')).at(-3);
 assert.ok(summary.startsWith(expected.split('\n')[0]+'\n2. 【CGDD010631】整单方案'));
 assert.match(summary,/第2行｜002.*行终止（剩余5→0）.*第3行｜003.*行终止（剩余10→0）.*第1行｜001.*160→60/s);
 assert.equal(r.summary.filter(row=>row.at(-3).includes('整单方案')).length,1);
 for(const rows of [r.detail,r.orderDetail]){
  assert.equal(rows.find(row=>row.includes('001')).at(-3),expected);
  assert.match(rows.find(row=>row.includes('002')).at(-3),/采购订单内第2行（累计入库0），原采购数量5，行终止/);
 }
});

test('同一物料多个订单的终止方案排在普通变更前，物料不能跨单，重复补充信息只提醒一次',()=>{
 const ids=['CGDD010631','CGDD010632'];
 const r=build([
  po(ids[0],120,'甲有限公司','001','未关闭','正常','国内事业部','甲',160,40,''),
  po(ids[1],5,'甲有限公司','001','未关闭','正常','国内事业部','甲',5,0,'')
 ],[fu(ids[0],20),fu(ids[1],0)]);
 assert.equal(r.summary[0].at(-3),[
  '1. 金蝶补充信息：金蝶缺OA号（采购订单号：CGDD010631、CGDD010632，履约运营OA：MDST-WCBH20260101001，建议金蝶补填）',
  '2. 【CGDD010632】建议整单关闭（整单剩余入库5件，1行拟终止合计5件）',
  '3. 【CGDD010631】整单方案：下推金蝶变更单',
  '   · 001（本行）：变更单第1行，先核实关联数量≤60，再将原采购数量160改为60，剩余入库数量为20'
 ].join('\n'));
});

test('已关闭原单全部入库后按履约未交付数量新建，先列金蝶补填 OA 提示',()=>{
 const expected='1. 金蝶补充信息：金蝶缺OA号（采购订单号：CGDD010182，履约运营OA：MDST-WCBH20251103001，建议金蝶补填）\n2. 无未关闭金蝶单-1010010018-添加5（原单CGDD010182已关闭且已全部入库，建议按履约新建采购订单数量5）｜采购主体：待核实｜OA备货流程号：MDST-WCBH20251103001｜履约表：徐英第2行未交付5件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）';
 for(const state of ['正常','业务关闭']){
  const original=po('CGDD010182','','甲有限公司','1010010018','已关闭',state,'国内事业部','运营甲',5,5,'');
  const demand=fu('CGDD010182',5,'甲','1010010018','国内事业部','国内事业部','运营甲',5,'MDST-WCBH20251103001');
  const r=build([original],[demand]);
  assert.equal(r.summary[0][C.SUMMARY.indexOf('建议金蝶更新动作')],expected);
  assert.equal(r.detail[0][C.DETAIL.indexOf('调整金蝶建议')],expected);
  assert.match(r.detail[0][C.DETAIL.indexOf('金蝶采购订单组成')],/已入库完毕（已关闭）/);
  assert.match(r.summaryRecords[0].fulfillmentAction,updateNewOrder);
  assert.match(r.detail[0][C.DETAIL.indexOf('建议履约表动作')],updateNewOrder);
  assert.equal(r.summaryRecords[0].difference,5);
  assert.equal(r.summaryRecords[0].status,'数量差异');
  assert.doesNotMatch(actions(build([original],[fu('CGDD010182',0,'甲','1010010018')])),/重启|新建采购订单/);
 }
});

test('原单已关闭时区分实际入库进度和关闭后归零的有效数量',()=>{
 const closed=(received,remaining)=>po('CGDD1',remaining,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',10,received);
 for(const [received,remaining] of [[11,''],['',0]]){
  const text=actions(build([closed(received,remaining)],[fu()]));
  assert.match(text,/新建采购订单数量5/);
  assert.doesNotMatch(text,/重启/);
 }
 for(const [received,remaining] of [[5,''],[0,10],['',10]]){
  const r=build([closed(received,remaining)],[fu()]);
  assert.match(r.detail[0][C.DETAIL.indexOf('金蝶采购订单组成')],/未全部入库/);
  const text=actions(r);
  assert.match(text,/原单CGDD1已关闭，建议订单重启/);
  assert.doesNotMatch(text,/新建采购订单/);
  assert.doesNotMatch(r.summaryRecords[0].fulfillmentAction,updateNewOrder);
 }
 // 同单同物料分两行，第一行入完不能掩盖第二行仍有剩余。
 assert.match(actions(build([closed(10,0),closed('',5)],[fu()])),/原单CGDD1已关闭，建议订单重启/);
 for(const [received,remaining] of [['',''],[-1,''],['异常','']]){
  const unknown=actions(build([closed(received,remaining)],[fu()]));
  assert.match(unknown,/请核实采购数量、累计入库数量和剩余入库数量/);
  assert.doesNotMatch(unknown,/建议订单重启|建议按履约新建采购订单/);
 }
});

test('多张已关闭单中有一张已全部入库时，不把已入完单一起重启',()=>{
 const done=po('CGDD1',0,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',10,10);
 const partial=po('CGDD2',5,'甲有限公司','001','已关闭','正常','国内事业部','运营甲',10,5);
 for(const orders of [[done,partial],[partial,done]]){
  const text=actions(build(orders,[fu('CGDD1+CGDD2')]));
  assert.match(text,/原单CGDD2已关闭，建议订单重启/);
  assert.doesNotMatch(text,/新建采购订单/);
 }
});

test('已关闭行不能把仍未关闭的空剩余订单变成补单',()=>{
 for(const id of ['CGDD1','CGDD2']){
  const r=build([po('CGDD1',''),po(id,0,'甲有限公司','001','已关闭')],[fu(id==='CGDD1'?id:'CGDD1+CGDD2',5)]);
  assert.equal(r.summary[0][SUM.金蝶剩余入库数量],null);
  assert.equal(r.summary[0][SUM.差额],null);
  assert.equal(r.summary[0].at(-3),'');
  assert.doesNotMatch(actions(r),/无未关闭金蝶单|新建采购订单/);
  assert.doesNotMatch(r.summary[0].at(-2),/删除采购订单号：CGDD1/);
 }
});

test('三张核对结果不论跟单员是否空白都隐藏双零行，保留原表和核对覆盖数',()=>{
 const purchase=source([
  po('CGDD1','','甲','001'),po('CGDD2',0,'甲','002'),po('CGDD3',0,'甲','003'),
  po('CGDD4',4,'甲','004'),po('CGDD5',0,'甲','005'),po('CGDD6','异常','甲','006')
 ],'po');
 const fulfillment=source([fu('CGDD3',0,'甲','003'),fu('CGDD5',4,'甲','005')],'f');
 const inputs={purchase,fulfillment},original=structuredClone(inputs);
 const r=C.build(inputs);
 assert.deepEqual(inputs,original);
 assert.equal(r.stats.coveredOpenPurchaseRows,6);
 assert.equal(r.stats.coveredFulfillmentRows,2);
 for(const [field,headers] of [['summary',C.SUMMARY],['detail',C.DETAIL],['orderDetail',C.ORDER_DETAIL]]){
  const rows=r[field],codes=rows.map(row=>row[headers.indexOf('物料编码')]);
  // 002 是 0 与缺失，003 是有跟单员的双零，004、005 为单边正数。
  assert.deepEqual(codes.sort(),['002','004','005','006'],field);
  assert.equal(r[field+'Search'].length,rows.length);
 }
 assert.equal(r.stats.summaryGroups,r.summary.length);
 assert.equal(r.stats.orderDetailCount,r.orderDetail.length);
 assert.equal(r.stats.totalGroups,4);
 assert.equal(r.stats.matchCounts['仅采购'],3);
 assert.equal(r.stats.matched,0);
 assert.equal(r.stats.errorCount,1);
 assert.equal(r.stats.blankQtyCount,1);
});

test('仅有无跟单员双零行时仍允许导出原表，三个结果和相关计数均为空',()=>{
 const r=build([po('CGDD1','')],[]);
 assert.equal(r.canExport,true);
 assert.equal(r.purchaseRows.length,1);
 for(const field of ['summary','detail','orderDetail'])assert.deepEqual(r[field],[]);
 for(const key of ['totalGroups','summaryGroups','orderDetailCount','matched','calibrationNeededCount','poCalibrationCount','oaCalibrationCount']){
  assert.equal(r.stats[key],0,key);
 }
});

test('金蝶剩余空白且履约未交付为零时结案，保留原始空白和零值，异常及有量记录仍提示',()=>{
 const inputs={purchase:source([po('CGDD1','')],'po'),fulfillment:source([fulfillmentLine(0,oaB)],'f')};
 const original=structuredClone(inputs),blank=C.build(inputs);
 assert.deepEqual(inputs,original);
 for(const field of ['summary','summarySearch','detail','detailSearch','orderDetail','orderDetailSearch'])assert.deepEqual(blank[field],[]);
 assert.equal(blank.records[0].pqty,null);
 assert.equal(blank.records[0].fqty,0);
 assert.equal(blank.stats.totalGroups,0);
 assert.equal(blank.stats.oaMismatchCount,0);
 assert.equal(blank.stats.coveredFulfillmentRows,1);
 assert.equal(blank.stats.coveredOpenPurchaseRows,1);
 assert.equal(blank.canExport,true);
 for(const [p,f] of [['',5],['',null],['',-1],['异常',0]]){
  const result=build([po('CGDD1',p)],[fu('CGDD1',f)]);
  for(const view of [result.summary,result.detail,result.orderDetail]){
   assert.equal(view.length,1);
   assert.equal(view[0][0],f===5?'数量差异':'信息异常');
  }
 }
});

test('多订单中剩余为零或空白的零需求明细结案，保留同组未结数量',()=>{
 const multi=build([po('CGDD1',0),po('CGDD2',5),po('CGDD3','')],[fu('CGDD1+CGDD2+CGDD3',0)]);
 assert.deepEqual(multi.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[5,0,-5]);
 assert.deepEqual(multi.orderDetail.map(row=>row[ORDER.单据编号]),['CGDD2']);
 assert.equal(multi.stats.orderDetailCount,1);
 assert.equal(multi.stats.coveredOpenPurchaseRows,3);
});

test('供应商变更按未交付全量新建，旧单仅终止剩余量，其他物料仍在途时不关单',()=>{
 const id='CGDD009589',code='1007010489',old='河北瑞朗德医疗器械科技集团有限公司',dest='迈德斯特（宁波）';
 const p=po(id,30,old,code,'未关闭','正常','国内事业部','运营甲',50,20);
 const f=fu(id,31,dest,code);
 const r=build([p],[f]);
 assert.equal(r.summary.length,2);
 const prior=r.summary.find(x=>x[SUM.供应商]===old),fresh=r.summary.find(x=>x[SUM.供应商]===dest);
 assert.equal(prior[SUM.金蝶剩余入库数量],30);
 assert.equal(prior[SUM.差额],-30);
 assert.equal(fresh[SUM.履约未交付数量],31);
 assert.equal(fresh[SUM.金蝶剩余入库数量]??0,0);
 assert.match(prior.at(-3),/CGDD009589】建议整单关闭.*30件/);
 assert.doesNotMatch(prior.at(-3),/新建采购订单/);
 assert.match(fresh.at(-3),/向迈德斯特（宁波）新建采购订单.*31件/);
 assert.doesNotMatch(fresh.at(-3),/行终止|整单关闭/);
 assert.match(fresh.at(-2),updateNewOrder);
 assert.match(r.orderDetail[0].at(-3),/行终止（剩余30→0）/);
 assert.doesNotMatch(actions(r),/变更单|调整到31|30→31|添加对应物料/);
 const partial=build([p,po(id,5,old,'002')],[f,fu(id,5,old,'002')]);
 assert.doesNotMatch(actions(partial),/整单关闭/);
 assert.match(partial.summary.find(x=>x[SUM.物料编码]===code&&x[SUM.供应商]===old).at(-3),/行终止（剩余30→0）/);
 const shared=build([p],[f,fu(id,30,old,code)]);
 assert.doesNotMatch(actions(shared),/行终止|整单关闭|下推金蝶变更单|调整到61/);
 assert.match(shared.summary.find(x=>x[SUM.供应商]===dest).at(-3),/新建采购订单.*31件/);
});

test('新供应商同物料按渠道分别新建，旧单只关闭一次，数量无效或为零不新建',()=>{
 const r=build([po()],[fu('CGDD1',6,'乙','001',divisionOne,americas),fu('CGDD1',3,'乙','001',divisionOne,multi)]);
 const notices=r.summary.filter(x=>x[SUM.供应商]==='乙');
 assert.equal(notices.length,2);
 assert.match(notices.find(x=>x[SUM.销售分渠道]===americas).at(-3),/向乙新建采购订单.*美洲部.*001.*6件/);
 assert.match(notices.find(x=>x[SUM.销售分渠道]===multi).at(-3),/向乙新建采购订单.*多渠道部.*001.*3件/);
 for(const q of [0,null,-1])assert.doesNotMatch(actions(build([po()],[fu('CGDD1',q,'乙')])),/新建采购订单/);
 const overlap=build([purchaseLine(5,'')],[fu('CGDD1',5,'乙'),fu('CGDD1',4,'乙','001',divisionOne,multi,'运营乙',0,oaB)]);
 assert.doesNotMatch(actions(overlap),/重叠|未分摊/);
 assert.equal(overlap.summary.filter(x=>x.at(-3).includes('整单关闭')).length,1);
 assert.deepEqual(overlap.summary.filter(x=>x.at(-3).includes('向乙新建采购订单')).map(x=>x[SUM.履约未交付数量]).sort(),[4,5]);
});

test('同物料同时有新旧供应商需求，原行已全部入库后各按自己的数量补单',()=>{
 for(const state of ['已关闭','未关闭']){
  const r=build([po('CGDD1',0,'甲有限公司','001',state,'正常','国内事业部','运营甲',10,10)],
   [fu('CGDD1',6,'乙'),fu('CGDD1',3,'甲')]);
  for(const rows of [r.summary,r.detail]){
   assert.equal(rows.length,2);
   const notes=rows.map(row=>row.at(-3));
   assert.match(notes.find(x=>x.includes('向乙新建')),/向乙新建采购订单.*6件.*履约表：徐英第2行未交付6件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）$/);
   assert.match(notes.find(x=>x.includes('已全部入库')),/已全部入库.*新建采购订单.*3.*履约表：徐英第3行未交付3件（事业部：国内事业部｜销售分渠道：国内事业部｜运营：运营甲）$/);
   for(const note of notes)assert.equal(note.match(/徐英第/g).length,1);
  }
  assert.equal(r.summary.find(row=>row[SUM.供应商]==='甲有限公司')[SUM.履约未交付数量],3);
  assert.doesNotMatch(actions(r),/行终止|没有足够|变更单/);
 }
});

test('同一履约简称唯一对应原供应商时，换供应商与已入完补单一起提醒',()=>{
 const r=build([po(),po('CGDD2',0,'乙有限公司','002','已关闭','正常','国内事业部','运营甲',10,10)],
  [fu('CGDD1',6,'乙'),fu('CGDD2',3,'乙','002')]);
 assert.equal(r.summary.filter(row=>row.at(-3).includes('新建采购订单')).length,1);
 assert.match(actions(r),/共9件/);
});

test('汇总按履约供应商和完整备货OA组合只提示一行，原单分别关闭，筛选后仍可看到全部新建数量',()=>{
 const codes=['001','002','003','004','005'];
 const p=codes.map((c,i)=>po('CGDD1'+i,5,'原厂有限公司',c));
 const f=codes.map((c,i)=>fu('CGDD1'+i,i+5,i===2?'另一家':'新工厂',c,'国内事业部','国内事业部','运营甲',0,[oaA,oaA,oaA,oaB,oaA+'+'+oaB][i]));
 const r=build(p,f);
 const notices=r.summary.filter(x=>x.at(-3).includes('新建采购订单'));
 assert.equal(notices.length,4);
 const group=notices.find(x=>x.at(-3).includes('共11件'));
 assert.match(group.at(-3),/新工厂/);
 assert.match(group.at(-3),/001｜5件/);
 assert.match(group.at(-3),/002｜6件/);
 assert.doesNotMatch(group.at(-3),/003｜|004｜|005｜/);
 assert.equal(r.summary.filter(x=>x.at(-3).includes('建议整单关闭')).length,5);
 assert.equal(r.detail.filter(x=>x.at(-3).includes('新建采购订单')).length,5);
 assert.ok(r.summary.filter(x=>x[SUM.供应商]!=='原厂有限公司').every(x=>updateNewOrder.test(x.at(-2))));
 const i=r.summary.findIndex(x=>['001','002'].includes(x[SUM.物料编码])&&x[SUM.供应商]==='新工厂'&&x!==group);
 const filtered=C.summaryAction(r.summaryLayout[i].parts,new Set());
 for(const note of [group.at(-3),filtered]){
  assert.match(note,/共11件/);
  assert.ok(note.includes('OA备货流程号：'+oaA));
  assert.match(note,/001｜5件.*履约表：徐英第2行未交付5件/);
  assert.match(note,/002｜6件.*履约表：徐英第3行未交付6件/);
  assert.doesNotMatch(note,/徐英第[456]行/);
 }
});

test('反终止按原采购订单全部明细编号，同物料的多行分别列出，不计回在途或重复提醒',()=>{
 const id='CGDD100001',org='虚构主体',a='1007010011',b='1007010075';
 const line=(code,q,received,state='业务终止',oa=oaA)=>[...po(id,q,'甲有限公司',code,'未关闭','正常',divisionOne,'王鑫',q+received,received,oa),org,state];
 const p=[line('其他',0,5,'正常'),line(a,8,2),line(a,0,10,'正常'),line(a,12,0),line(b,20,8),line(b,7,0,'业务终止',oaB)];
 const out=build([],[a,b].map(code=>fu(id,20,'甲',code,divisionOne,multi,'王鑫',0,oaA)),{purchase:makeBook([...ph,'采购组织','业务终止'],p)});
 const notes=out.summary.map(row=>row.at(-3)).filter(x=>x.includes('反终止'));
 assert.equal(notes.length,2);
 const restored=code=>out.summary.find(row=>row[SUM.物料编码]===code&&row[SUM.履约未交付数量]===20);
 assert.match(restored(a).at(-3),/CGDD100001.*采购订单内第2行（8件）、第4行（12件）.*反终止.*恢复在途20件/);
 assert.match(restored(b).at(-3),/CGDD100001.*采购订单内第5行（20件）.*反终止.*恢复在途20件/);
 assert.doesNotMatch(actions(out),/第6行（7件）|变更单第|新建采购订单/);
 for(const code of [a,b])assert.match(restored(code).at(-2),/反终止后保留原采购订单号CGDD100001/);
 assert.equal(out.detail.filter(x=>x.at(-3).includes('反终止')).length,2);
 assert.equal(out.purchaseRows[1].effectiveQty,0);
 assert.equal(out.orderDetail.some(row=>row[ORDER.业务终止]==='业务终止'),false);
});

test('同单有已入完行和异渠道在途行，异渠道新建时不再同时提示反终止',()=>{
 const line=(q,received,oa,state)=>[...channelPo('001',q,received).with(1,oa),state];
 const purchase=makeBook([...ph,'业务终止'],[line(10,0,oaB,'正常'),line(0,5,oaA,'正常'),line(8,2,oaA,'业务终止')]);
 const out=build([],[channelFu('001',8,americas),channelFu('001',10,multi).with(3,oaB)],{purchase});
 const text=out.detail.find(r=>r[DIFF.履约OA备货号]===oaA).at(-3);
 assert.match(text,/美洲部新单第1行 8件|美洲部.*新建采购订单.*8件/);
 assert.doesNotMatch(text,/反终止|采购订单内第[12]行|调整到18/);
});

test('原采购单无此物料，不能拿其他订单上不同 OA、运营的已终止行来反终止',()=>{
 const demand=code=>fu('CGDD010842',20,'甲',code,divisionOne,multi,'王鑫',0,oaA);
 const p=[[...po('CGDD010842',0,'甲有限公司','其他','已关闭','正常',divisionOne,'王鑫',1,1),'正常'],
  ...['1007010011','1007010075'].map(code=>[...po('CGDD012968',20,'甲有限公司',code,'未关闭','正常',divisionOne,'赵恬幸',20,0,oaB),'业务终止'])];
 const out=build([],['1007010011','1007010075'].map(demand),{purchase:makeBook([...ph,'业务终止'],p)});
 const note=out.summary.find(row=>row.at(-3).includes('共40件')).at(-3);
 assert.equal(note.match(/CGDD010842.*无此物料.*未找到可反终止行/g).length,2);
 assert.doesNotMatch(note,/CGDD012968|采购订单内第/);
 for(const row of out.detail)assert.match(row.at(-3),/未找到可反终止行/);
});

test('不把异 OA、跨事业部、异运营、已入完或余量无法核实的终止行指定为反终止行',()=>{
 const row=[...purchaseLine(5,oaA,1),'业务终止'];
 const compare=p=>actions(build([],[fulfillmentLine(5)],{purchase:makeBook([...ph,'业务终止'],[p])}));
 assert.match(compare(row),/CGDD1.*采购订单内第1行（5件）.*反终止/);
 for(const alt of [row.with(1,oaB), row.with(1,''),row.with(2,divisionOne),row.with(3,'运营乙'),
   row.with(7,6).with(8,0),row.with(7,6),row.with(8,''),row.with(9,'已关闭'),row.with(8,4).with(6,5)]){
  assert.doesNotMatch(compare(alt),/采购订单内第1行.*反终止/);
 }
});

test('异 OA 已终止原单不能反终止，按金蝶采购组织提示新单主体，汇总只写一次，筛选后仍显示',()=>{
 const id='CGDD012001',oa='MDST-WCBH20260414007',org='浙江迈德斯特医疗器械科技有限公司';
 const codes=['1007010504','1007010505','1007010506','1007010519','1007010578','1007010579'],qty=[135,380,250,120,135,135];
 const purchase=makeBook(['采购组织',...ph,'业务终止'],codes.map((c,i)=>[i?'':org,...po(id,qty[i],'钰民有限公司',c,'未关闭','正常','海外事业一部','运营甲',qty[i],0,oaB),'业务终止']));
 const f=codes.map((c,i)=>fu(id,qty[i],'钰民',c,'海外事业一部','海外事业一部*美洲部','运营甲',0,oa));
 const r=build([],f,{purchase});
 const notes=r.summary.map(row=>row.at(-3)).filter(x=>x.includes('新建采购订单'));
 assert.equal(notes.length,1);
 assert.match(notes[0],/6条明细，共1155件/);
 assert.ok(notes[0].split('\n')[0].includes('采购主体：'+org));
 assert.equal(notes[0].split(org).length,2);
 assert.equal(r.detail.filter(row=>row.at(-3).includes('采购主体：'+org)).length,6);
 assert.ok(C.summaryAction(r.summaryLayout[4].parts,new Set()).includes('采购主体：'+org));
});

test('同一OA同一供应商不同采购主体逐项标明，不使用别的订单主体补空',()=>{
 const p=['甲公司','乙公司','/'].map((name,i)=>[...po('CGDD1'+i,0,'甲有限公司','00'+i,'未关闭','正常','国内事业部','运营甲',10,10),name]);
 const f=p.map((v,i)=>fu(v[0],i+1,'甲',v[5]));
 const r=build([],f,{purchase:makeBook([...ph,'采购主体'],p)});
 const notes=r.summary.map(row=>row.at(-3)).filter(x=>x.includes('新建采购订单'));
 assert.equal(notes.length,3);
 assert.equal(r.summary.reduce((sum,row)=>sum+row[SUM.履约未交付数量],0),6);
 for(const [i,org] of ['甲公司','乙公司','待核实'].entries()){
  const note=r.summary.find(row=>row[SUM.物料编码]==='00'+i).at(-3);
  assert.ok(note.includes('新建采购订单数量'+(i+1))&&note.includes('采购主体：'+org),note);
  assert.ok(r.orderDetail.find(row=>row[ORDER.物料编码]==='00'+i).at(-3).includes('采购主体：'+org));
 }
});

test('供应商变更沿用金蝶原单采购组织，原单主体冲突时提示核实',()=>{
 const p=po('CGDD1',5);
 const run=rows=>build([],[fu('CGDD1',6,'新供应商')],{purchase:makeBook([...ph,'采购组织'],rows)});
 const r=run([[...p,'宁波公司']]);
 for(const k of ['summary','detail'])assert.match(r[k].find(row=>row.at(-3).includes('新建采购订单')).at(-3),/向新供应商新建采购订单.*采购主体：宁波公司/);
 assert.match(r.orderDetail[0].at(-3),/行终止/);
 assert.doesNotMatch(r.orderDetail[0].at(-3),/新建采购订单/);
 const conflict=run([[...p,'宁波公司'],[...p,'浙江公司']]);
 assert.match(conflict.summary.find(row=>row.at(-3).includes('新建采购订单')).at(-3),/采购主体：待核实/);
 assert.doesNotMatch(actions(conflict),/采购主体：[宁浙]/);
});

test('原物料已入完或已终止的数量差异按OA和供应商集中提示，空OA不合并',()=>{
 const p=['001','002','003','004'].map((c,i)=>po('CGDD1'+i,0,'甲有限公司',c,i===1?'已关闭':'未关闭','正常','国内事业部','运营甲',10,10));
 const f=p.map((v,i)=>fu(v[0],i+1,'甲',v[5],'国内事业部','国内事业部','运营甲',0,i<2?oaA:''));
 const r=build(p,f);
 assert.equal(r.summary.filter(x=>x.at(-3).includes('新建采购订单')).length,3);
 assert.match(r.summary.find(x=>x[SUM.物料编码]==='001').at(-3),/共3件/);
 assert.equal(r.detail.filter(x=>x.at(-3).includes('新建采购订单')).length,4);
});

test('单号唯一时仍提示供应商名称冲突，双零行直接结案',()=>{
 const a='北京甲方医疗有限公司',b='广州乙方电子有限公司';
 for(const directory of [null,makeBook(['供应商名称','供应商简称'],[[a,'北京甲方'],[b,'广州乙方']])]){
  for(const q of [0,5]){
   const r=build([po('CGDD1',q,a)],[fu('CGDD1',q,b)],{directory});
   if(q===0){
    assert.equal(r.stats.totalGroups,0);
    for(const rows of [r.summary,r.detail,r.orderDetail])assert.deepEqual(rows,[]);
    continue;
   }
   for(const rows of [r.summary,r.detail]){
    assert.equal(rows.length,2);
    const note=rows.find(row=>row.at(-3).includes('新建采购订单')).at(-3);
    assert.match(note,/供应商名称差异/);assert.ok(note.includes(a)&&note.includes(b));
    assert.equal(rows.filter(row=>/整单关闭|行终止/.test(row.at(-3))).length,1);
   }
   assert.match(r.orderDetail[0].at(-3),/行终止/);
   assert.doesNotMatch(r.orderDetail[0].at(-3),/新建采购订单/);
  }
 }
 assert.doesNotMatch(actions(build([po('CGDD1',5,a)],[fu('CGDD1',5,'北京甲方')])),/供应商名称差异/);
});

test('汇总按事业部＋销售分渠道＋供应商＋物料编码分组，按五条原则生成单号级换行调整建议且不含单元格坐标',()=>{
 // 不同采购主体的可用余量不能互抵，仍在各自原单做调整。
 const orders=[
   po('CGDD1',4,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',10,6,'MDST-WCBH20260101001'),
   po('CGDD2',8,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',12,4,'MDST-WCBH20260101002'),
   po('CGDD3',30,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',50,20,'MDST-WCBH20260101003'),
   po('CGDD4',70,'甲有限公司','002','未关闭','正常','国内事业部','运营甲',90,20,'MDST-WCBH20260101003')
 ];
 const r=build(orders,
  [fu('CGDD1',7,'甲','001','国内事业部','国内事业部','运营甲',3,'MDST-WCBH20260101001'),
   fu('CGDD2',5,'甲','001','国内事业部','国内事业部','运营甲',7,'MDST-WCBH20260101002'),
   fu('CGDD3+CGDD4',60,'甲','002','国内事业部','国内事业部','运营甲',40,'MDST-WCBH20260101003')],
  {purchase:makeBook([...ph,'采购组织'],orders.map((row,i)=>[...row,['甲主体','乙主体'][i]]))}
 );
 assert.equal(r.summaryRecords.length,2,'同一组的不同 OA 号合并汇总');
 assert.deepEqual(r.summary.find(row=>row[SUM.物料编码]==='001').slice(SUM.金蝶剩余入库数量,SUM.差额+1),[12,12,0]);
 const g1=r.records.find(x=>x.poIds.includes('CGDD1')),g2=r.records.find(x=>x.poIds.includes('CGDD2')),g3=r.records.find(x=>x.poIds.includes('CGDD3'));
 // 原则1：履约 > 金蝶剩余 => 原单添加差异数量
 assert.equal(g1.status,'数量差异');assert.equal(g1.difference,3);assert.equal(g1.targetRemaining,7);
 assert.deepEqual(g1.action.split('\n'),[
  '1. 【CGDD1】整单方案：无需关闭，在原单CGDD1添加对应物料差异数量',
  '   · 001（本行）：变更单第1行，剩余入库4 → 原采购订单变更（原采购订单数量由10调整到13）'
 ]);
 // 原则2&3：单物料调少 => 下推金蝶变更单（原采购数量12改为9，剩余入库数量为5），原单号不变，履约表无需改单号
 assert.equal(g2.status,'数量差异');assert.equal(g2.difference,-3);assert.equal(g2.targetRemaining,5);
 assert.deepEqual(g2.action.split('\n'),[
  '1. 【CGDD2】整单方案：下推金蝶变更单',
  '   · 001（本行）：变更单第1行，先核实关联数量≤9，再将原采购数量12改为9，剩余入库数量为5'
 ]);
 assert.equal(g2.fulfillmentAction,'');
 // 原则4&5：多单调少（含归0）=> 归零行终止，其他调减行下推变更单，剩余归0的单号在履约表建议删除并保留有效单号
 assert.deepEqual(g3.action.split('\n'),[
  '1. 【CGDD3】整单方案：行终止',
  '   · 002（本行）：采购订单内第1行（累计入库20），原采购数量50，行终止（剩余30→0）',
  '2. 【CGDD4】整单方案：下推金蝶变更单',
  '   · 002（本行）：变更单第1行，先核实关联数量≤80，再将原采购数量90改为80，剩余入库数量为60'
 ]);
 const poCol=C.ORDER_DETAIL.indexOf('单据编号'),actCol=C.ORDER_DETAIL.indexOf('调整金蝶建议');
 assert.equal(g1.orderTargets.get('CGDD1'),7);
 assert.equal(g2.orderTargets.get('CGDD2'),5);
 assert.equal(g3.orderTargets.get('CGDD3'),0);
 assert.equal(g3.orderTargets.get('CGDD4'),60);
 assert.match(r.orderDetail.find(row=>row[poCol]==='CGDD4')[actCol],/【CGDD4】整单方案：下推金蝶变更单/);
 assert.equal(g1.merchandiser,'徐英');
 // 汇总表新增「来源位置」列：简单写明哪个表、哪个sheet、第几行，不含文件名后缀和字母坐标
 const locCol=C.SUMMARY.indexOf('来源位置');
 assert(locCol>=0);
 const sum002=r.summary.find(row=>row[C.SUMMARY.indexOf('物料编码')]==='002');
 assert.equal(sum002[C.SUMMARY.indexOf('运营')],'运营甲');
 assert.equal(sum002[C.SUMMARY.indexOf('金蝶订单号')],'CGDD3\nCGDD4');
 assert.equal(sum002[locCol],'订单履约表｜徐英｜第4行\n采购订单表｜Sheet1｜第4、5行');
 assert.doesNotMatch(sum002[locCol],/\.xlsx|\b[A-Z]+\d+\b/);
 // 空白数量不入待核对：履约未交付>0 归类为「数量差异」，履约=0 或 双边均为空（仅采购空剩余）归类为「一致」
 const blank=build(
  [po('CGDD012015','','甲有限公司','1015010069','未关闭','正常'),
   po('CGDD013725','','甲有限公司','1015010069','未关闭','正常'),
   po('CGDD012016','','甲有限公司','1015010070','未关闭','正常'),
   po('CGDD012017','','甲有限公司','1015010071','未关闭','正常')],
  [fu('CGDD012015+CGDD013725',5,'甲','1015010069'),
   fu('CGDD012016',0,'甲','1015010070')]
 );
 const blankPos=blank.records.find(x=>x.code==='1015010069');
 const blankZero=blank.records.find(x=>x.code==='1015010070');
 const blankPoOnly=blank.records.find(x=>x.code==='1015010071');
 assert.equal(blankPos.status,'数量差异');
 assert.equal(blankZero.status,'一致');
 assert.equal(blankZero.difference,0);
 assert.equal(blankPoOnly.status,'一致');
 assert.equal(blankPoOnly.pqty,0);
 assert.equal(blankPoOnly.fqty,0);
 assert.equal(blankPoOnly.difference,0);
 assert.equal(blank.summaryRecords.some(x=>x.code==='1015010071'),false);
 assert.equal(blank.stats.pendingCount,0);
 assert.equal(blank.stats.blankQtyCount,2);
 assert.equal(blankPos.action,'');
 assert.match(blankPos.fulfillmentAction,/CGDD012015.*重新导出.*5件[\s\S]*CGDD013725.*重新导出.*5件/);
 assert.equal(blankZero.action,'');
 assert.equal(blankZero.fulfillmentAction,'');
 assert.equal(blankPoOnly.action,'');
 // 三单合并中前两单已关闭/剩余空需删除、第三单有效保留 => 单号集合未完全一致归「数量差异」，明确分条列出删留单号且已关闭单不体现在金蝶订单号列
 const tri=build(
  [po('CGDD004824',0,'甲有限公司','1015010088','已关闭','业务关闭'),
   po('CGDD010983','','甲有限公司','1015010088','未关闭','正常'),
   po('CGDD011660',15,'甲有限公司','1015010088','未关闭','正常')],
  [fu('CGDD004824+CGDD010983+CGDD011660',15,'甲','1015010088')]
 );
 assert.equal(tri.records[0].status,'一致');
 assert.equal(tri.records[0].difference,0);
 assert.deepEqual(tri.records[0].poIds,['CGDD010983','CGDD011660']);
 assert.deepEqual(tri.records[0].fulfillmentAction.split('\n'),[
  '1. 删除采购订单号：CGDD004824、CGDD010983',
  '2. 保留采购订单号：CGDD011660'
 ]);
 // 合并多单中部分老单在金蝶未查到 => 不阻塞有效单比对，归「数量差异」，明确分条删除未查到单号并保留有效单号
 const partial=build(
  [po('CGDD014570',10,'甲有限公司','1015010099','未关闭','正常')],
  [fu('CGDD014570+CGDD014510',10,'甲','1015010099')]
 );
 assert.equal(partial.records[0].status,'一致');
 assert.equal(partial.records[0].difference,0);
 assert.match(partial.records[0].action,/金蝶未查到采购订单号：CGDD014510/);
 assert.deepEqual(partial.records[0].fulfillmentAction.split('\n'),[
  '1. 删除采购订单号：CGDD014510',
  '2. 保留采购订单号：CGDD014570'
 ]);
 // 多单调小时调至0的单号建议删除，调至非0的单号通过变更单保留原单号
 assert.deepEqual(g3.fulfillmentAction.split('\n'),[
  '1. 删除采购订单号：CGDD3',
  '2. 保留采购订单号：CGDD4'
 ]);
});

test('同单逐行区分部分调减、剩余归零、调增，未变更的物料不重复提醒',()=>{
 // 情形1：CGDD013725 中 1015010065 调少（原采购80→60，剩余50→30），同单 1015010110 履约一致保留不动
 const r1=build(
  [po('CGDD012015','','甲有限公司','1015010110','未关闭','正常','国内事业部','甲',20,20,'MDST-OA1'),
   po('CGDD012015',15,'甲有限公司','1015010999','未关闭','正常','国内事业部','甲',30,15,'MDST-OA1'),
   po('CGDD013725',20,'甲有限公司','1015010110','未关闭','正常','国内事业部','甲',40,20,'MDST-OA1'),
   po('CGDD013725',50,'甲有限公司','1015010065','未关闭','正常','国内事业部','甲',80,30,'MDST-OA1')],
  [fu('CGDD012015+CGDD013725',20,'甲','1015010110','国内事业部','国内事业部','甲',20,'MDST-OA1'),
   fu('CGDD013725',30,'甲','1015010065','国内事业部','国内事业部','甲',30,'MDST-OA1')]
 );
 const rec110=r1.records.find(x=>x.code==='1015010110');
 const rec065=r1.records.find(x=>x.code==='1015010065');
 const rec999=r1.records.find(x=>x.code==='1015010999');
 assert.equal(rec110.status,'一致');
 assert.equal(rec110.difference,0);
 // 每张采购订单的整单方案只保留在唯一主承载行（优先调少／需变更行）：CGDD013725 留在 1015010065，1015010999 没有履约记录仅提示查漏，1015010110 不重复建议金蝶更新动作
 assert.deepEqual(rec065.action.split('\n'),[
  '1. 【CGDD013725】整单方案：下推金蝶变更单',
  '   · 1015010065（本行）：变更单第2行，先核实关联数量≤60，再将原采购数量80改为60，剩余入库数量为30'
 ]);
 assert.equal(rec999.action,'');
 assert.match(rec999.fulfillmentAction,/查漏.*CGDD012015.*1015010999.*15件/);
 assert.equal(rec110.action,'','未变更的物料不跟随其他物料合并调整');
 // 1015010110 留在原单 CGDD013725 不动，履约删空剩余的 CGDD012015 并明确保留 CGDD013725；1015010065 下推变更单原单号不变
 assert.deepEqual(rec110.fulfillmentAction.split('\n'),[
  '1. 删除采购订单号：CGDD012015',
  '2. 保留采购订单号：CGDD013725'
 ]);
 assert.equal(rec065.fulfillmentAction,'');

 // 情形2：调少且同单有履约明确为零的物料 => 先终止再调减
 const r2=build(
  [po('CGDD010092',120,'甲有限公司','1015010065','未关闭','正常','国内事业部','甲',250,130,'MDST-OA1'),
   po('CGDD010092',40,'甲有限公司','M2','未关闭','正常','国内事业部','甲',60,20,'MDST-OA1')],
  [fu('CGDD010092',80,'甲','1015010065','国内事业部','国内事业部','甲',130,'MDST-OA1'),
   fu('CGDD010092',0,'甲','M2','国内事业部','国内事业部','甲',20,'MDST-OA1')]
 );
 assert.deepEqual(r2.records.find(x=>x.code==='1015010065').action.split('\n'),[
  '1. 【CGDD010092】整单方案：1条行终止，另1条下推金蝶变更单',
  '   · M2（同单）：采购订单内第2行（累计入库20），原采购数量60，行终止（剩余40→0）',
  '   · 1015010065（本行）：变更单第1行，先核实关联数量≤210，再将原采购数量250改为210，剩余入库数量为80'
 ]);
 assert.equal(r2.records.find(x=>x.code==='1015010065').fulfillmentAction,'');

 // 情形3：同单既有调少又有调大 => 统一走下推金蝶变更单，分别给出变更前后采购数量，履约均保留原单号
 const r3=build(
  [po('CGDD700',50,'甲有限公司','M1','未关闭','正常','国内事业部','甲',50,0,'MDST-OA1'),
   po('CGDD700',15,'甲有限公司','M2','未关闭','正常','国内事业部','甲',25,10,'MDST-OA1')],
  [fu('CGDD700',30,'甲','M1','国内事业部','国内事业部','甲',0,'MDST-OA1'),
   fu('CGDD700',25,'甲','M2','国内事业部','国内事业部','甲',10,'MDST-OA1')]
 );
 assert.deepEqual(r3.records.find(x=>x.code==='M1').action.split('\n'),[
  '1. 【CGDD700】整单方案：下推金蝶变更单',
  '   · M1（本行）：变更单第1行，先核实关联数量≤30，再将原采购数量50改为30，剩余入库数量为30',
  '   · M2（同单）：变更单第2行，剩余入库15 → 原采购订单变更（原采购订单数量由25调整到35）'
 ]);
 for(const rows of [r3.detail,r3.orderDetail]){
  assert.match(rows.find(r=>r.includes('M2')).at(-3),/【CGDD700】与物料M1合并调整，变更单第2行，.*由25调整到35/);
 }
 assert.equal(r3.records.find(x=>x.code==='M1').fulfillmentAction,'');
 assert.equal(r3.records.find(x=>x.code==='M2').fulfillmentAction,'');

 // 情形4：履约多 OA 命中一个即可。数量一致的空剩余提示仅保留在明细，不跨 OA 组合合并调单。
 const r4=build(
  [po('CGDD012015','','甲有限公司','1015010110','未关闭','正常','全球招商事业部','甲',20,20,'MDST-OA1'),
   po('CGDD012015','','甲有限公司','1015010069','未关闭','正常','全球招商事业部','甲',10,10,'MDST-OA2'),
   po('CGDD013725',25,'甲有限公司','1015010065','未关闭','正常','全球招商事业部','甲',25,0,'MDST-OA1'),
   po('CGDD013725',10,'甲有限公司','1015010068','未关闭','正常','全球招商事业部','甲',10,0,'MDST-OA1'),
   po('CGDD013725','','甲有限公司','1015010069','未关闭','正常','全球招商事业部','甲',10,10,'MDST-OA2'),
   po('CGDD013725',20,'甲有限公司','1015010110','未关闭','正常','全球招商事业部','甲',20,0,'MDST-OA1')],
  [fu('CGDD013725',0,'甲','1015010065','全球招商事业部','全球招商事业部','甲',0,'MDST-OA1'),
   fu('CGDD013725',17,'甲','1015010068','全球招商事业部','全球招商事业部','甲',0,'MDST-OA1'),
   fu('CGDD012015+CGDD013725',0,'甲','1015010069','全球招商事业部','全球招商事业部','甲',10,'MDST-OA2+MDST-GYLTB20260907235'),
   fu('CGDD012015+CGDD013725',20,'甲','1015010110','全球招商事业部','全球招商事业部','甲',20,'MDST-OA1+MDST-GYLTB20261117258')]
 );
 const withPlan3725=r4.summaryRecords.filter(x=>x.action.includes('【CGDD013725】整单方案'));
 assert.equal(withPlan3725.length,1,'CGDD013725 整单方案在核对结果中只应出现一次');
 assert.equal(withPlan3725[0].code,'1015010065');
 assert.doesNotMatch(withPlan3725[0].action,/1015010069|1015010110/);
 assert.equal(r4.summaryRecords.find(x=>x.code==='1015010068').action,'');
 assert.match(withPlan3725[0].action,/1015010068.*10→17/);
 assert.match(r4.records.find(x=>x.code==='1015010068').action,/【CGDD013725】与物料1015010065合并调整，变更单第1行，.*由10调整到17/);
 assert.ok(!r4.summaryRecords.some(x=>x.code==='1015010069'),'两张采购单剩余都空白且未交付为零，OA 不一致也结案');
 assert.equal(r4.summaryRecords.find(x=>x.code==='1015010110').action,'');
 assert.equal(r4.detail.find(x=>x[DIFF.物料编码]==='1015010110').at(-3),'');
});

test('多采购订单号合并在一个单元格：逐单校准已入库完毕（已关闭／未关闭待关单）与在途，即使合计数一致也纳入校准明细',()=>{
 const r=build(
  [po('CGDD1',0,'甲有限公司','001','已关闭','业务关闭','国内事业部','甲',100,100,'MDST-WCBH20260101001'),
   po('CGDD2',0,'甲有限公司','001','未关闭','正常','国内事业部','甲',50,50,'MDST-WCBH20260101001'),
   po('CGDD3',20,'甲有限公司','001','未关闭','正常','国内事业部','甲',80,60,'MDST-WCBH20260101001')],
  [fu('CGDD1+CGDD2+CGDD3',20,'甲','001','国内事业部','国内事业部','甲',210,'MDST-WCBH20260101001')]
 );
 assert.equal(r.records.length,1);
 const rec=r.records[0];
 assert.equal(rec.status,'一致');
 assert.equal(rec.difference,0);
 assert.equal(rec.poCal.category,'含未关闭待关单');
 assert.equal(rec.needsCalibration,true);
 assert.match(rec.poCal.text,/合并3单/);
 assert.match(rec.poCal.text,/已入库完毕\(已关闭\)1单\[CGDD1\]/);
 assert.match(rec.poCal.text,/已入库完毕\(未关闭待关单\)1单\[CGDD2\]/);
 assert.match(rec.poCal.text,/在途1单\[CGDD3\(剩20\)\]/);
 assert.equal(r.detail.length,1,'数量一致但需校准单号状态的记录也会进入差异明细');
 const poCol=C.ORDER_DETAIL.indexOf('单据编号'),receiptCol=C.ORDER_DETAIL.indexOf('单据入库状态');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD1'),undefined,'已关闭金蝶单不体现在金蝶订单明细');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD2')[receiptCol],'已入库完毕（未关闭待关单）');
 assert.equal(r.orderDetail.find(x=>x[poCol]==='CGDD3')[receiptCol],'在途未完（剩20）');
});

test('CGDD012719 同格两个 OA 按物料汇总并核对履约 OA，40 对 40 时不提示分项少填 15 件',()=>{
 const id='CGDD012719',a='MDST-WCBH20260514002',b='MDST-WCBH20260514003';
 const order=(code,q,received=0)=>po(id,q,'易乐有限公司',code,'未关闭','正常','国内事业部','甲',q+received,received,b+'+'+a);
 const demand=(code,q,oa)=>fu(id,q,'易乐',code,'国内事业部','国内事业部','甲',0,oa);
 const r=C.build({
  purchase:source([order('1010010169',10,10),order('1010010169',30),order('1010010225',30)],'po'),
  fulfillment:withStages([demand('1010010169',40,b),demand('1010010225',30,a)],[[0,17,0,8],[0,30,0,0]])
 });
 assert.equal(r.stats.oaCalibrationCount,0);
 assert.equal(r.summary.length,2);
 for(const row of r.summary){
  assert.equal(row[0],'一致');
  assert.equal(row[SUM.OA备货流程号],row[SUM.物料编码]==='1010010169'?b:a);
  assert.equal(row[SUM.金蝶剩余入库数量],row[SUM.履约未交付数量]);
 }
 assert.equal(r.detail.length,0);
 assert.deepEqual(r.summary.find(row=>row[SUM.物料编码]==='1010010169').slice(SUM.金蝶剩余入库数量,SUM.差额+1),[40,40,0]);
 assert.ok([...r.summary,...r.orderDetail].every(row=>row.at(-2)===''));
 assert.equal(r.orderDetail.length,3);
 for(const row of r.orderDetail)assert.equal(row[ORDER.金蝶OA备货号],row[ORDER.履约OA备货号]);
 assert.doesNotMatch(JSON.stringify([r.summary,r.detail,r.orderDetail]),/校准OA号|OA校准|OA号不一致/);
 for(const row of r.purchaseRows)assert.deepEqual(row.oaIds,[a,b]);
});

test('CGDD012719 同单同物料唯一履约需求，原 OA 已入完、另一行有余额，合计相等即一致',()=>{
 const id='CGDD012719',a='MDST-WCBH20260514002',b='MDST-WCBH20260514003',p=[],f=[];
 for(const [code,q] of [['1010010225',30],['1010010226',20]]){
  p.push(po(id,'','易乐有限公司',code,'未关闭','业务关闭','国内事业部','甲',q,q,a),
   po(id,q,'易乐有限公司',code,'未关闭','正常','国内事业部','甲',q,'',b));
  f.push(fu(id,q,'易乐',code,'国内事业部','国内事业部','甲',0,a));
 }
 for(const orders of [p,[...p].reverse()]){
  const out=build(orders,f);
  assert.deepEqual(out.summary.map(r=>[r[0],r[SUM.OA备货流程号],r[SUM.物料编码],...r.slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1)]),[
   ['一致',a,'1010010225',30,30,0,'',''],['一致',a,'1010010226',20,20,0,'','']
  ]);
  assert.equal(out.detail.length,0);
  assert.equal(out.orderDetail.length,4);
  assert.deepEqual(out.orderDetail.map(row=>row[ORDER.金蝶OA备货号]).sort(),[a,a,b,b]);
  assert.ok(out.orderDetail.every(row=>row[0]==='一致'&&!row.at(-3)&&!row.at(-2)));
 }
});

test('同单多行合计按四项汇总，每行只计一次，零需求不占用，异常仍需核对',()=>{
 const p=[purchaseLine(3),purchaseLine(4,oaB),purchaseLine(3,oaB)];
 const match=build(p,[fulfillmentLine(4),fulfillmentLine(6),fulfillmentLine(0,oaB)]);
 assert.equal(match.summary.length,1);
 assert.deepEqual(match.summary[0].slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1),[10,10,0,'','']);
 assert.equal(match.summary[0][0],'一致');
 assert.equal(match.orderDetail.reduce((n,r)=>n+r[ORDER.有效未交付数量],0),10);
 const noHit=build(p,[fulfillmentLine(10,'MDST-WCBH20261231001')]);
 assert.equal(noHit.summary[0][0],'OA号不一致');
 const bad=build(p,[fulfillmentLine(10),fulfillmentLine(null,oaB)]);
 assert.ok(bad.summary.some(row=>row[0]==='信息异常'));
 assert.ok(!bad.summary.some(row=>row[0]==='一致'));
 const other=build([purchaseLine(3),purchaseLine(7,oaB)],[fulfillmentLine(10),fulfillmentLine(7,oaB,'')]);
 assert.equal(other.summary.length,1);
 assert.deepEqual(other.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,17,7]);
 const wrongQty=build(p,[fulfillmentLine(9)]);
 assert.ok(wrongQty.summary.some(r=>r[0]==='数量差异'));
});

test('同物料跨 OA 按四项汇总，各采购单的数量在明细中只计一次',()=>{
 const pair=oaA+'+'+oaB;
 const other=po('CGDD2',9,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',9,0,oaA);
 const r=build([purchaseLine(15,pair),purchaseLine(40,oaA),other],[fulfillmentLine(40,oaA),fulfillmentLine(15,oaB),fulfillmentLine(9,oaA,'CGDD2')]);
 assert.equal(r.records.length,2);
 assert.equal(r.summary.length,1);
 assert.deepEqual(r.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[64,64,0]);
 for(const rec of r.records){
  assert.equal(rec.status,'一致');
  assert.equal(rec.purchase.length,rec.poIds.includes('CGDD1')?2:1);
  assert.deepEqual(rec.poOaIds,rec.fOaIds);
  assert.equal(rec.pqty,rec.fqty);
 }
 assert.equal(r.detail.length,0);
});

test('迈锐 1015010082：零需求引用同单不分摊，两个 OA 的 16+20 与未交付 36 一致',()=>{
 const a='MDST-WCBH20260113002',b='MDST-WCBH20260117002',c='MDST-GYLTB20261008243';
 const order=(id,q,oa)=>po(id,q,'迈锐有限公司','1015010082','未关闭','正常','全球招商事业部','陈晓霞',20,20-q,oa);
 const demand=(ids,qty,oa)=>fu(ids,qty,'迈锐','1015010082','全球招商事业部','全球招商事业部','陈晓霞',0,oa);
 const combined=demand('CGDD013603+CGDD013602',36,a+'+'+b);
 const zero=fu('CGDD013602',0,'迈锐','1015010082','全球招商事业部','全球招商事业部','汪雨琪',4,c);
 for(const rows of [
  [combined,zero],[zero,combined],
  [demand('CGDD013602\nCGDD013603',36,a+'\n'+b),zero],
  [demand('CGDD013602、CGDD013603、CGDD013602',16,b+'＋'+a+'＋'+b),zero,demand('CGDD013603+CGDD013602',20,a+'+'+b)],
  [combined,demand('CGDD013602\nCGDD013603',0,c)]
 ]){
  const r=build([order('CGDD013602',16,a),order('CGDD013603',20,b)],rows);
  assert.equal(r.summary.length,1);
  const live=r.summary[0];
  assert.equal(live[0],'一致');
  assert.equal(live[SUM.OA备货流程号],a+'\n'+b);
  assert.equal(live[SUM.金蝶订单号],'CGDD013602\nCGDD013603');
  assert.deepEqual(r.orderDetail.filter(row=>row[ORDER.基准履约未交付]===36).map(row=>[row[ORDER.单据编号],row[ORDER.金蝶OA备货号],row[ORDER.有效未交付数量]]),[['CGDD013602',a,16],['CGDD013603',b,20]]);
  assert.deepEqual(live.slice(SUM.金蝶剩余入库数量,SUM.建议履约表动作+1),[36,36,0,'','']);
  assert.equal(r.detail.length,0);
  assert.equal(r.orderDetail.length,2);
  assert.equal(r.stats.totalGroups,1);
  assert.equal(r.orderDetail.reduce((n,row)=>n+row[ORDER.有效未交付数量],0),36);
  assert.doesNotMatch(actions(r),/未分摊|行终止|变更单/);
 }
});

test('履约同格多 OA 按完整编号交集校验，保留原编号、单号及数量核对',()=>{
 const third='MDST-WCBH20260101003',pair=oaB+'\n'+oaA;
 for(const ref of [oaA,oaB,third+'＋'+oaB]){
  const out=build([purchaseLine(5,ref)],[fulfillmentLine(5,pair)]);
  assert.equal(out.summary[0][0],'一致');
  assert.equal(out.detail.length,0);
  assert.deepEqual(out.records[0].poOaIds,C.oaNumbers(ref).ids);
  assert.deepEqual(out.records[0].fOaIds,[oaA,oaB]);
  assert.equal(out.stats.oaCalibrationCount,0);
 }
 const mismatch=build([purchaseLine(5,oaA+'0')],[fulfillmentLine(5,pair)]);
 assert.equal(mismatch.summary[0][0],'OA号不一致');
 assert.match(actions(mismatch),/OA校准/);
 const qty=build([purchaseLine(5,oaB)],[fulfillmentLine(7,pair)]);
 assert.equal(qty.summary[0][0],'数量差异');
 assert.deepEqual(qty.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[5,7,2]);
 assert.doesNotMatch(actions(qty),/OA校准|履约多出/);
 for(const id of ['','CGDD99']){
  const fallback=build([purchaseLine(5,oaB)],[fulfillmentLine(5,pair,id)]);
  assert.equal(fallback.records[0].matchMode,'按OA备货号');
  assert.doesNotMatch(actions(fallback),/金蝶未查到OA|OA校准/);
  assert.match(fallback.summary[0].at(-2),id?/请将 CGDD99 修正为 CGDD1/:/徐英第2行.*补填采购订单号 CGDD1.*5件/);
  assert.ok(!fallback.summary[0].at(-2).includes(oaA));
 }
});

test('履约多个 OA 对应多单时，数量一致且任一 OA 命中即不重复提示',()=>{
 const pair=oaA+'+'+oaB,third='MDST-WCBH20260101003';
 for(const ref of ['',third,oaB]){
  const other=po('CGDD2',3,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',3,0,ref);
  const out=build([purchaseLine(5,pair),other],[fulfillmentLine(8,pair,'CGDD2+CGDD1')]);
  const matched=out.orderDetail.find(r=>r[ORDER.单据编号]==='CGDD1'),second=out.orderDetail.find(r=>r[ORDER.单据编号]==='CGDD2');
  assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[8,8,0]);
  assert.equal(matched.at(-3),'');
  assert.equal(matched.at(-2),'');
  assert.equal(out.summary[0][0],'一致');
  assert.equal(second.at(-3),'');
  assert.equal(second.at(-2),'');
  assert.equal(out.detail.length,0);
 }
});

test('等量合计中另一单已命中 OA 时免提示，双方无有效 OA 不提示补号',()=>{
 const live=purchaseLine(5,oaA);
 for(const blank of ['','无','/']){
  const other=po('CGDD2',3,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',3,0,blank);
  const result=build([live,other],[fulfillmentLine(8,oaA,'CGDD1+CGDD2')]);
  const note=result.summary[0].at(-3);
  assert.equal(note,'');
  assert.equal(result.stats.oaCalibrationCount,0);
  assert.equal(result.orderDetail.find(row=>row[ORDER.单据编号]==='CGDD1').at(-3),'');
  const unmatched=build([other],[]);
  assert.doesNotMatch(actions(unmatched),/金蝶缺OA号|补填|先核实履约表/);
  assert.equal(unmatched.stats.oaCalibrationCount,0);
 }
 const neither=build([purchaseLine(5,'')],[fulfillmentLine(5,'')]);
 assert.equal(neither.summary[0].at(-3),'');
 assert.equal(neither.stats.oaCalibrationCount,0);
 const settled=build([purchaseLine(0,'')],[fulfillmentLine(0,'')]);
 assert.equal(settled.summary.length,0);
});

test('多张订单各自命中履约任一 OA，重复引用不重复计数，未找到采购单仍提示',()=>{
 const a=oaA,b=oaB,c='MDST-WCBH20260101003',pair=b+'+'+a;
 const purchases=[purchaseLine(16,pair,4),po('CGDD2',20,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',20,0,b)];
 const zero=fulfillmentLine(0,c,'CGDD2+CGDD1');
 const r=build(purchases,[fulfillmentLine(36,pair,'CGDD1+CGDD2'),zero]);
 const live=r.records.find(rec=>rec.fqty===36);
 assert.deepEqual([live.status,live.pqty,live.purchase.length],['一致',36,2]);
 const missing=build(purchases,[fulfillmentLine(36,pair+'+'+c,'CGDD1+CGDD2+CGDD3'),zero]);
 const note=missing.records.find(rec=>rec.fqty===36);
 assert.deepEqual([note.pqty,note.oaCal.category],[36,'OA号一致']);
 assert.doesNotMatch(note.action,/OA校准|金蝶未查到OA/);
 assert.match(note.action,/金蝶未查到采购订单号：CGDD3/);
 assert.doesNotMatch(note.action,/重叠/);
});

test('立宇 1015010059：零未交付的运营不触发事业部和销售分渠道差异，仍提示补 OA',()=>{
 const id='CGDD010781',code='1015010059',oa='MDST-WCBH20260226001';
 const purchase=po(id,98,'立宇有限公司',code,'未关闭','正常','国内事业部','无',100,2,'无');
 const active=fu(id,98,'立宇',code,'国内事业部','国内事业部','贺慧',1,oa);
 const settled=fu(id,0,'立宇',code,'销售部-工厂','销售部-工厂','陈倩',1,oa);
 for(const rows of [[active,settled],[settled,active]]){
  const out=build([purchase],rows);
  assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[98,98,0]);
  assert.equal(out.fulfillmentRows.length,2);
  assert.equal(out.records.find(r=>r.fqty===98).fulfillment.length,1);
  for(const sheet of [out.summary,out.detail,out.orderDetail]){
   assert.equal(sheet.length,1);
   assert.equal(sheet[0][0],'OA号不一致');
   assert.equal(sheet[0].at(-3),'1. 金蝶补充信息：金蝶缺OA号（采购订单号：CGDD010781，履约运营OA：'+oa+'，建议金蝶补填）');
  }
 }
});

test('仅排除明确为零的履约归属，保留非零差异、空白异常和金蝶余量处理',()=>{
 const domestic=fulfillmentLine(5);
 const other=q=>fu('CGDD1',q,'甲','001','销售部-工厂','销售部-工厂','乙',0,oaA);
 const p=[purchaseLine(5)];
 const mixed=build(p,[fulfillmentLine(0),other(5)]);
 assert.match(actions(mixed),/事业部不一致（金蝶：国内事业部；履约：销售部-工厂）/);
 assert.match(actions(mixed),/销售分渠道不一致（金蝶：国内事业部；履约：销售部-工厂）/);
 const invalid=build(p,[domestic,other('')]);
 assert.equal(invalid.records[0].fqty,null);
 assert.match(actions(invalid),/未交付空/);
 const zero=build(p,[other('0.00')]);
 assert.equal(zero.summary[0][0],'数量差异');
 assert.deepEqual(zero.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[5,0,-5]);
 assert.doesNotMatch(actions(zero),/事业部不一致|销售分渠道不一致/);
 assert.match(actions(zero),/行终止/);
});

test('零需求不占用采购数量，非零记录数量一致但 OA 不同时仍校准',()=>{
 const r=build([purchaseLine(20)],[fulfillmentLine(0),fulfillmentLine(20,oaB)]);
 const zero=r.records.find(x=>x.fqty===0),live=r.records.find(x=>x.fqty===20);
 assert.equal(zero.status,'一致');
 assert.equal(zero.pqty,null);
 assert.equal(zero.difference,null);
 assert.equal(zero.action,'');
 assert.equal(zero.fulfillmentAction,'');
 assert.equal(r.summaryRecords.length,1);
 assert.equal(r.summaryRecords[0].fqty,20);
 assert.equal(live.status,'OA号不一致');
 assert.equal(live.pqty,20);
 assert.equal(live.difference,0);
 assert.match(live.action,/OA校准/);
 assert.doesNotMatch(actions(r),/重叠|行终止/);
 assert.equal(r.detail.length,1);
 assert.equal(r.detail[0][DIFF.履约未交付数量],20);
 assert.equal(r.stats.matched,0);
 assert.equal(r.stats.diffCount,0);
 assert.equal(r.stats.oaMismatchCount,1);
 assert.equal(r.orderDetail.length,1);
 assert.equal(r.orderDetail[0][ORDER.剩余入库数量],20,'金蝶原始剩余数量不改');
 assert.equal(r.orderDetail[0][ORDER.基准履约未交付],20);
});

test('跨 OA 反复引用同一采购行，未交付均明确为零时只终止一次，保留原始关联',()=>{
 const r=build([purchaseLine(15)],[fulfillmentLine(0),fulfillmentLine(0,oaB)]);
 assert.equal(r.fulfillmentRows.length,2);
 assert.equal(r.summary.length,1);
 assert.deepEqual(r.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[15,0,-15]);
 assert.equal(r.orderDetail.length,1);
 assert.equal(r.orderDetail[0][ORDER.有效未交付数量],15);
 assert.match(r.summary[0].at(-3),/整单关闭/);
 assert.match(r.detail[0].at(-3),/行终止（剩余15→0）/);
});

test('零需求不抢占按 OA 找回的单号或按核心维度找回的无号订单',()=>{
 const wrong=build([purchaseLine(8)],[fulfillmentLine(0),fulfillmentLine(8,oaA,'CGDD9')]);
 const live=wrong.records.find(r=>r.fqty===8);
 assert.equal(live.status,'单号有误');
 assert.equal(live.pqty,8);
 const history=build([purchaseLine(8,'')],[fulfillmentLine(0,''),fulfillmentLine(8,'','')]);
 const row=history.records.find(r=>r.fqty===8);
 assert.equal(row.matchMode,'按核心维度');
 assert.deepEqual([row.status,row.pqty,row.difference],['一致',8,0]);
 for(const r of [history,wrong])assert.doesNotMatch(actions(r),/重叠|行终止|新建采购订单/);
});

test('零需求同时引用共用单和独立单，只对独立单剩余量作调减建议',()=>{
 const r=build([purchaseLine(5),po('CGDD2',3)],[fulfillmentLine(5),fulfillmentLine(0,oaA,'CGDD1+CGDD2')]);
 const zero=r.records.find(x=>x.fqty===0);
 assert.equal(zero.pqty,3);
 assert.match(zero.action,/CGDD2/);
 assert.doesNotMatch(zero.action,/CGDD1|重叠/);
 assert.deepEqual(r.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[8,5,-3]);
 const shared=r.orderDetail.find(row=>row[ORDER.单据编号]==='CGDD1'&&row[ORDER.基准履约未交付]===0);
 assert.deepEqual(shared.slice(ORDER.剩余入库数量,ORDER.调整金蝶建议+1),[5,null,0,null,'']);
});

test('无金蝶单且未交付明确为零时直接结案，保留履约原行，不进入结果或差异统计',()=>{
 const inputs={purchase:source([], 'po'),fulfillment:source([
  fulfillmentLine(0,oaB,'CGDD9'),fulfillmentLine('0.00',oaB,'CGDD9'),fulfillmentLine(0,'','')
 ],'f')};
 const original=structuredClone(inputs),r=C.build(inputs);
 assert.deepEqual(inputs,original);
 for(const key of ['records','summary','summarySearch','detail','detailSearch','orderDetail','orderDetailSearch'])assert.deepEqual(r[key],[],key);
 assert.equal(r.fulfillmentRows.length,3);
 assert.equal(r.stats.coveredFulfillmentRows,3);
 assert.equal(r.stats.totalGroups,0);
 assert.equal(r.stats.diffCount,0);
 assert.equal(r.stats.onlyFulfillmentCount,0);
 assert.equal(r.canExport,true);
});

test('无单零需求先结案再汇总，不掩盖同组有量记录、已匹配订单和异常数量',()=>{
 const live=fulfillmentLine(5),missing=fulfillmentLine(0,oaA,'CGDD9');
 const r=build([purchaseLine(5)],[live,missing]);
 assert.deepEqual(r.summary,build([purchaseLine(5)],[live]).summary);
 assert.equal(r.detail.length,0);
 assert.equal(r.stats.coveredFulfillmentRows,2);
 const open=build([], [missing,fulfillmentLine(4,oaA,'CGDD8')]);
 assert.equal(open.summary[0][SUM.履约未交付数量],4);
 assert.equal(open.summary[0][SUM.金蝶订单号],'CGDD8');
 assert.equal(open.stats.diffCount,1);
 assert.match(open.summary[0].at(-3),/新建采购订单数量4件/);
 assert.doesNotMatch(actions(open),/历史已结案|核实并删除/);
 for(const qty of [null,'','非数值',-1]){
  const invalid=build([], [fulfillmentLine(qty)]);
  assert.equal(invalid.detail[0][0],'信息异常');
 }
 assert.match(actions(build([purchaseLine(5)],[fulfillmentLine(0)])),/行终止/);
});

test('同组重复单号去重后金蝶实际剩余大于零，汇总仍报差异，保留无效履约数量提示',()=>{
 const same=build([purchaseLine(5),po('CGDD2',3)],[fulfillmentLine(0),fulfillmentLine(0,oaA,'CGDD1+CGDD2')]);
 assert.equal(same.summary.length,1);
 assert.deepEqual(same.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[8,0,-8]);
 assert.equal(same.summary[0][0],'数量差异');
 assert.doesNotMatch(actions(same),/重叠/);
 const mixed=build([purchaseLine(5),po('CGDD2',3)],[fulfillmentLine(0),fulfillmentLine(2,oaB),fulfillmentLine(3,oaA,'CGDD2')]);
 assert.equal(mixed.summary.length,1);
 assert.deepEqual(mixed.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[8,5,-3]);
 assert.equal(mixed.summary[0][0],'数量差异');
 const sameOrder=mixed.records.find(r=>r.fqty===3);
 assert.deepEqual([sameOrder.pqty,sameOrder.fqty,sameOrder.difference,sameOrder.status],[3,3,0,'一致']);
 assert.doesNotMatch(actions(mixed),/重叠/);
 const changed=mixed.records.find(r=>r.fqty===2);
 assert.deepEqual([changed.pqty,changed.difference],[5,-3]);
 assert.match(changed.action,/原采购数量5改为2/);
 const missing=build([purchaseLine(5)],[fulfillmentLine(0,oaB,'CGDD9')]);
 assert.equal(missing.records.length,1);
 assert.equal(missing.records[0].planKind,'仅采购');
 for(const qty of [null,'','非数值']){
  const invalid=build([purchaseLine(5)],[fulfillmentLine(qty),fulfillmentLine(0,oaB)]);
  assert.equal(invalid.records.find(x=>x.fqty===null).status,'信息异常');
 }
});

test('同格多 OA 未命中或缺号需校准，同一行对应两笔有效需求时合计核对',()=>{
 const pair=oaA+'+'+oaB;
 const unmatched=build([purchaseLine(40,pair)],[fulfillmentLine(40,'MDST-WCBH20260514099')]);
 assert.equal(unmatched.records[0].oaCal.category,'OA号不一致');
 assert.match(unmatched.records[0].fulfillmentAction,/校准OA号/);
 const absent=build([purchaseLine(40,pair)],[fulfillmentLine(40,'')]);
 assert.equal(absent.records[0].oaCal.category,'履约缺OA号');
 const overlap=build([purchaseLine(40,pair)],[fulfillmentLine(15,oaA),fulfillmentLine(25,oaB),fulfillmentLine(0,'')]);
 assert.equal(overlap.records.length,2);
 const zero=overlap.records.find(r=>r.fqty===0);
 assert.equal(zero.status,'一致');
 assert.doesNotMatch(zero.action,/重叠/);
 const live=overlap.records.find(r=>r.fqty===40);
 assert.deepEqual([live.pqty,live.status,live.action],[40,'一致','']);
 assert.equal(overlap.orderDetail.length,1);
});

test('OA号校准：精准识别OA号一致、金蝶缺OA号、履约缺OA号与OA号不一致',()=>{
 const r=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101001'),
   po('CGDD2',5,'甲有限公司','002','未关闭','正常','国内事业部','甲',10,5,''),
   po('CGDD3',5,'甲有限公司','003','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101003'),
   po('CGDD4',5,'甲有限公司','004','未关闭','正常','国内事业部','甲',10,5,'MDST-WCBH20260101099')],
  [fu('CGDD1',5,'甲','001','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101001'),
   fu('CGDD2',5,'甲','002','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101002'),
   fu('CGDD3',5,'甲','003','国内事业部','国内事业部','甲',5,''),
   fu('CGDD4',5,'甲','004','国内事业部','国内事业部','甲',5,'MDST-WCBH20260101004')]
 );
 const byCode=code=>r.records.find(x=>x.code===code);
 assert.equal(byCode('001').status,'一致');assert.equal(byCode('001').oaCal.category,'OA号一致');assert.equal(byCode('001').needsCalibration,false);
 assert.equal(byCode('002').status,'OA号不一致');assert.equal(byCode('002').oaCal.category,'金蝶缺OA号');assert.match(byCode('002').oaCal.text,/MDST-WCBH20260101002/);assert.match(byCode('002').action,/金蝶补充信息：金蝶缺OA号（采购订单号：CGDD2，履约运营OA：MDST-WCBH20260101002，建议金蝶补填）/);
 assert.equal(byCode('003').status,'OA号不一致');assert.equal(byCode('003').oaCal.category,'履约缺OA号');assert.match(byCode('003').oaCal.text,/MDST-WCBH20260101003/);
 assert.equal(byCode('004').status,'OA号不一致');assert.equal(byCode('004').oaCal.category,'OA号不一致');assert.match(byCode('004').oaCal.text,/采购订单号：CGDD4，金蝶OA号：MDST-WCBH20260101099，履约表OA号：MDST-WCBH20260101004/);
 assert.equal(r.stats.oaCalibrationCount,3);
 assert.equal(r.stats.oaMismatchCount,3);
 assert.equal(r.stats.diffCount,0,'数量一致的 OA 不一致记录不归入数量差异');
 assert.equal(r.detail.length,3,'OA待校准项均进入差异明细');
 // 履约表填多个 OA 备货流程号，金蝶命中一个即可。
 const extraFuOa=build(
  [po('CGDD501',20,'甲有限公司','M501','未关闭','正常','国内事业部','甲',20,0,'MDST-WCBH20260113002')],
  [fu('CGDD501',20,'甲','M501','国内事业部','国内事业部','甲',0,'MDST-WCBH20260113002+MDST-GYLTB20260907235')]
 );
 assert.equal(extraFuOa.summaryRecords[0].status,'一致');
 assert.equal(extraFuOa.stats.oaMismatchCount,0);
 assert.equal(extraFuOa.stats.diffCount,0);
 assert.equal(extraFuOa.summaryRecords[0].action,'');
 assert.equal(extraFuOa.detail.length,0);
});

test('邢芳芳无采购订单号列时自动以QA备货流程号（OA号）为基准匹配，单号未命中时用OA反查线索',()=>{
 const p=source([
  po('CGDD10',5,'甲有限公司','002','未关闭','正常','销售部-工厂','无',12,7,'MDST-WCBH20260918001'),
  po('CGDD20',8,'甲有限公司','003','未关闭','正常','国内事业部','甲',10,2,'MDST-WCBH20260918002')
 ],'po');
 const f=source([fu('CGDD9999',8,'甲','003','国内事业部','国内事业部','甲',2,'MDST-WCBH20260918002')],'f');
 f.book.Sheets.邢芳芳=X.utils.aoa_to_sheet([['QA备货流程号','供应商简称','物料编码','事业部','销售分渠道','未交付数量'],['MDST-WCBH20260918001','甲','002','销售部-工厂','销售部-工厂',6]]);
 const r=C.build({purchase:p,fulfillment:f});
 const xing=r.records.find(x=>x.code==='002'&&x.pqty>0);
 assert.equal(xing.merchandiser,'邢芳芳');
 assert.equal(xing.matchMode,'按OA备货号');
 assert.equal(xing.fqty,5);
 assert.equal(xing.action,'');
 assert.match(xing.fulfillmentAction,/邢芳芳第2行.*补填采购订单号 CGDD10.*5件/);
 const gap=r.summaryRecords.find(x=>x.code==='002');
 assert.equal(gap.status,'数量差异');
 assert.equal(gap.difference,1);
 assert.match(gap.action,/新建采购订单数量1件/);
 assert.doesNotMatch(gap.action,/调整到13|变更单/);
 const hintRec=r.records.find(x=>x.code==='003');
 assert.equal(hintRec.status,'单号有误');
 assert.equal(hintRec.difference,0);
 assert.equal(hintRec.action,'');
 assert.match(hintRec.fulfillmentAction,/履约采购订单号填写有误：请将 CGDD9999 修正为 CGDD20/);
});

test('金蝶四态口径：未关闭两态均取剩余入库，已关闭两态未交付均按 0 计',()=>{
 const r=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5,'MDST-OA1'),
   po('CGDD2',3,'甲有限公司','002','未关闭','业务关闭','国内事业部','甲',10,7,'MDST-OA2'),
   po('CGDD3',99,'甲有限公司','003','已关闭','正常','国内事业部','甲',100,1,'MDST-OA3'),
   po('CGDD4',88,'甲有限公司','004','已关闭','业务关闭','国内事业部','甲',100,12,'MDST-OA4'),
   po('CGDD5',77,'甲有限公司','005','已关闭','正常','国内事业部','甲',100,23,'MDST-OA5')],
  [fu('CGDD1',5,'甲','001','国内事业部','国内事业部','甲',5,'MDST-OA1'),
   fu('CGDD2',3,'甲','002','国内事业部','国内事业部','甲',7,'MDST-OA2'),
   fu('CGDD3',0,'甲','003','国内事业部','国内事业部','甲',1,'MDST-OA3'),
   fu('CGDD4',4,'甲','004','国内事业部','国内事业部','甲',12,'MDST-OA4'),
   fu('CGDD5',2,'甲','005','国内事业部','国内事业部','甲',23,'MDST-OA5')]
 );
 const byCode=code=>r.records.find(x=>x.code===code);
 assert.equal(byCode('001').status,'一致');assert.equal(byCode('001').pqty,5);
 assert.equal(byCode('002').status,'一致');assert.equal(byCode('002').pqty,3);
 assert.equal(byCode('003').status,'一致');assert.equal(byCode('003').pqty,0);assert.equal(byCode('003').difference,0);
 assert.equal(byCode('004').status,'数量差异');assert.equal(byCode('004').pqty,0);assert.equal(byCode('004').difference,4);assert.equal(byCode('004').targetRemaining,4);assert.deepEqual(byCode('004').poIds,[]);
 assert.equal(byCode('005').status,'数量差异');assert.equal(byCode('005').pqty,0);assert.equal(byCode('005').difference,2);assert.equal(byCode('005').targetRemaining,2);assert.deepEqual(byCode('005').poIds,[]);
 assert.equal(r.stats.closedAnomalyCount,0);
 assert.equal(r.orderDetail.length,2,'金蝶订单明细不体现已关闭单据');
 assert.equal(r.stats.stateCounts['未关闭+正常'],1);
 assert.equal(r.stats.stateCounts['未关闭+业务关闭'],1);
 assert.equal(r.stats.stateCounts['已关闭+正常'],2);
 assert.equal(r.stats.stateCounts['已关闭+业务关闭'],1);
});

test('商品维度表、花名册与分渠道表映射两边归属与产品线／系列，重叠单号归数量差异且不出现待核对',()=>{
 const product=makeBook(['物料编码','销售产品线','销售系列','SKU','金蝶名称'],[['001','护理线','电动床系列','SKU-001','护理床']],'商品维度表.xlsx');
 const roster=makeBook(['姓名','一级部门'],[['张三','海外事业一部']],'花名册.xlsx');
 const channels=makeBook(['运营','销售分渠道','事业部'],[['张三','海外事业一部*欧盟组','海外事业一部']],'分渠道表.xlsx');
 const r=build(
  [po('CGDD1',3,'甲有限公司','001','未关闭','正常','旧事业部','张三',10,7,'MDST-OA1'),
   po('CGDD2',7,'甲有限公司','001','未关闭','正常','旧事业部','张三',10,3,'MDST-OA1')],
  [fu('CGDD1+CGDD2',10,'甲','001','旧事业部','旧渠道','张三',10,'MDST-OA1')],
  {product,roster,channels}
 );
 assert.equal(r.records[0].status,'一致');
 assert.equal(r.records[0].channel,'海外事业一部*欧盟组');
 assert.equal(r.records[0].productLine,'护理线');
 assert.equal(r.records[0].series,'电动床系列');
 // 数量一致仅事业部不一致时不再归入数量差异，但仍在动作与差异明细中保留事业部不一致提示
 const divDiff=build(
  [po('CGDD1',5,'甲有限公司','001','未关闭','正常','国内事业部','甲',10,5,'MDST-OA1')],
  [fu('CGDD1',5,'甲','001','海外事业一部','海外事业一部*美洲部','甲',5,'MDST-OA1')]
 );
 assert.equal(divDiff.records[0].status,'一致');
 assert.equal(divDiff.stats.diffCount,0);
 assert.match(divDiff.records[0].action,/事业部不一致/);
 assert.equal(divDiff.detail.length,1);
 const overlap=build(
  [purchaseLine(3),po('CGDD2',7,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',7,0)],
  [fu('CGDD1+CGDD2',10,'甲','001'),fu('CGDD1',3,'甲','001')]
 );
 assert.equal(overlap.summary.length,1);
 assert.equal(overlap.summary[0][0],'数量差异');
 assert.ok(overlap.records.every(x=>x.merchandiser));
 assert.deepEqual(overlap.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[10,13,3]);
 assert.equal(overlap.orderDetail.reduce((n,row)=>n+row[ORDER.有效未交付数量],0),10);
 assert.doesNotMatch(actions(overlap),/重叠|未分摊/);
});

test('电控生产部按供应商精确归类，三表统一显示且不影响原核对数量、需处理范围和操作',()=>{
 const label='电控生产部配件',name='电控生产部';
 const orders=[po('CGDD1',5,name),po('CGDD2',5,name,'002'),po('CGDD3',5,name+'外协厂','003'),po('CGDD4',5,name,'004')];
 const demand=[fu('CGDD1',3,name),fu('CGDD2',5,name,'002'),fu('CGDD3',3,name+'外协厂','003'),fu('',0,name,'005')];
 const r=build(orders,demand);
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  const changed=rows.find(row=>row.includes('001'));
  assert.equal(changed[0],label);
  assert.match(changed.at(-3),/原采购数量10改为8/);
  assert.equal(rows.find(row=>row.includes('003'))[0],'数量差异');
  assert.equal(rows.find(row=>row.includes('004'))[0],label);
  assert.ok(!rows.some(row=>row.includes('005')));
 }
 assert.deepEqual(r.summary.find(row=>row[SUM.物料编码]==='001').slice(SUM.金蝶剩余入库数量,SUM.差额+1),[5,3,-2]);
 assert.ok(!r.detail.some(row=>row[DIFF.物料编码]==='002'));
 for(const rows of [r.summary,r.orderDetail]){
  const equal=rows.find(row=>row.includes('002'));
  assert.equal(equal[0],label);
  assert.equal(r.originalStatusByRow.get(equal),'一致');
  assert.equal(equal.at(-3),'');
 }
 assert.equal(r.stats.electricPartsCount,3);
 assert.equal(r.stats.diffCount,1);
 assert.equal(r.stats.matched,0);
 assert.equal(r.stats.totalGroups,4);
});

test('电控生产部按名录简称归类，缺少有效数量时仍提示核对',()=>{
 const directory=makeBook(['供应商名称','供应商简称'],[['甲有限公司','电控生产部']]);
 const r=build([po('CGDD1')],[fu('CGDD1','','电控生产部')],{directory});
 for(const rows of [r.summary,r.detail,r.orderDetail]){
  assert.equal(rows[0][0],'电控生产部配件');
  assert.equal(r.originalStatusByRow.get(rows[0]),'信息异常');
 }
 assert.equal(r.summary[0][SUM.差额],null);
 assert.match(r.summary[0].at(-2),/补充未交付数量/);
 assert.equal(r.stats.electricPartsCount,1);
});

test('公式重算不改原表缓存，仅脏数据入信息异常，未填单号／OA归数量差异，绝不出现待核对',()=>{
 const p=source([po('CGDD1',12,'甲有限公司','001','未关闭','正常','国内事业部','甲',12,0,'MDST-OA1')],'po');
 const f=source([fu('CGDD1',0,'甲','001','国内事业部','国内事业部','甲',0,'MDST-OA1')],'f'),s=f.book.Sheets.徐英;
 s.H2={t:'n',f:'SUBTOTAL(109,J2:J3)',v:0};s.J2={t:'n',v:5};s.J3={t:'n',v:7};s.K2={t:'e',f:'#REF!',v:23};s['!rows']=[{},{hidden:true},{hidden:true}];s['!autofilter']={ref:'A1:K3',filterColumn:[{}]};s['!ref']='A1:K3';
 const r=C.build({purchase:p,fulfillment:f});assert.equal(r.records[0].status,'一致');assert.equal(r.records[0].fqty,12);assert.equal(s.H2.v,0);
 const bad=build(
  [po('CGDD2',8,'乙有限公司','002','','异常态')],
  [fu('','4','乙','002','国内事业部','国内事业部','甲',0,'历史订单'),
   fu('CGDD9',-3,'乙','003','国内事业部','国内事业部','甲',0,'MDST-OA9')]
 );
 assert(bad.records.some(x=>x.status==='信息异常'&&x.action.includes('关闭状态')&&x.action.includes('业务关闭')));
 assert(bad.records.some(x=>x.status==='数量差异'&&x.merchandiser&&x.action.includes('OA备货流程号')));
 assert(bad.records.some(x=>x.status==='信息异常'&&x.merchandiser&&x.action.includes('负数')));
 assert(bad.records.every(x=>['一致','数量差异','信息异常'].includes(x.status)));
 assert(bad.summaryRecords.every(x=>['一致','数量差异','信息异常'].includes(x.status)));
 // 采购订单表第一列（如单据编号列或首列）为「合计」／「合计：」的汇总行直接跳过，不归入信息异常
 const poTotalBook=X.utils.book_new();
 X.utils.book_append_sheet(poTotalBook,X.utils.aoa_to_sheet([
  ['单据编号','供应商','物料编码','剩余入库数量','关闭状态','业务关闭'],
  ['CGDD100','甲有限公司','M100',10,'未关闭','正常'],
  ['合计','','',10,'',''],
  ['合计：','','',10,'','']
 ]),'Sheet1');
 const totalRes=C.build({purchase:{book:poTotalBook,filename:'采购订单.xlsx'},fulfillment:source([fu('CGDD100',10,'甲','M100','国内事业部','国内事业部','甲',10,'')],'f')});
 assert.equal(totalRes.purchaseRows.length,1);
 assert.equal(totalRes.stats.errorCount,0);
 assert.equal(totalRes.records.length,1);
 // 销售分渠道为「大合同」且无具体物料编码 => 归为「策备订单」，不算信息异常
 const reserveRes=build(
  [po('CGDD100',10,'甲有限公司','M100','未关闭','正常','国内事业部','甲',10,0,'MDST-OA1')],
  [fu('CGDD200',20,'甲','','国内事业部','大合同','甲',0,'MDST-OA2'),
   fu('CGDD201',5,'甲','','国内事业部','普通渠道','甲',0,'MDST-OA3')]
 );
 const reserveRec=reserveRes.records.find(x=>x.channel==='大合同');
 const normalBadRec=reserveRes.records.find(x=>x.channel==='普通渠道');
 assert.equal(reserveRec.status,'策备订单');
 assert.match(reserveRec.action,/策备订单（销售分渠道为大合同，无具体物料编码）/);
 assert.doesNotMatch(reserveRec.action,/物料编码为空/);
 assert.equal(normalBadRec.status,'信息异常');
 assert.equal(reserveRes.stats.reserveOrderCount,1);
 assert.equal(reserveRes.stats.errorCount,1);
 // 金蝶剩余入库数量和履约未交付数量都是 0 => 直接算一致，金蝶不用调整／不新建，履约表也不用调整（即使同单有其他调少物料或 OA 不同）
 const zeroRes=build(
  [po('CGDD800',0,'甲有限公司','Z1','未关闭','正常','国内事业部','甲',50,50,'MDST-OA-OLD'),
   po('CGDD800',40,'甲有限公司','Z2','未关闭','正常','国内事业部','甲',40,0,'MDST-OA-OLD'),
   po('CGDD801',0,'甲有限公司','Z3','未关闭','正常','国内事业部','甲',10,10,'MDST-OA1'),
   po('CGDD802',0,'甲有限公司','Z3','已关闭','业务关闭','国内事业部','甲',20,20,'MDST-OA1')],
  [fu('CGDD800',0,'甲','Z1','国内事业部','国内事业部','甲',50,'MDST-OA-NEW'),
   fu('CGDD800',15,'甲','Z2','国内事业部','国内事业部','甲',0,'MDST-OA-OLD'),
   fu('CGDD801+CGDD802',0,'甲','Z3','国内事业部','国内事业部','甲',30,'MDST-OA1')]
 );
 const z1=zeroRes.records.find(x=>x.code==='Z1');
 const z2=zeroRes.records.find(x=>x.code==='Z2');
 const z3=zeroRes.records.find(x=>x.code==='Z3');
 assert.equal(z1.status,'一致');
 assert.equal(z1.action,'');
 assert.equal(z1.fulfillmentAction,'');
 assert.equal(z1.needsCalibration,false);
 assert.doesNotMatch(z2.action,/Z1/);
 assert.equal(z3.status,'一致');
 assert.equal(z3.action,'');
 assert.equal(z3.fulfillmentAction,'');
 assert.equal(zeroRes.detail.length,1);
 // 订单履约表里的供应商在金蝶完全不存在（如「电控生产部」）=> 不弹空待确认框，直接以履约表供应商为基准进入核对结果
 const internalSup=build(
  [po('CGDD900',10,'甲有限公司','M900','未关闭','正常','国内事业部','甲',10,0,'MDST-OA9')],
  [fu('CGDD900',10,'甲','M900','国内事业部','国内事业部','甲',0,'MDST-OA9'),
   fu('',12,'电控生产部','M901','电控事业部','电控事业部','运营乙',0,'MDST-OA10')]
 );
 assert.equal(internalSup.choices.length,0);
 const dkRec=internalSup.summaryRecords.find(x=>x.supplierName==='电控生产部');
 assert(dkRec,'核对结果应保留订单履约表中的电控生产部');
 assert.equal(dkRec.status,'电控生产部配件');
 assert.equal(dkRec.fqty,12);
 assert.doesNotMatch(dkRec.action,/供应商对应关系待确认/);
 // 运营多人带 + 号自动省略加号并按一人一行展示
 const multiOwner=build(
  [po('CGDD910',5,'甲有限公司','M910','未关闭','正常','国内事业部','张青青+钟佳燕+张燕婷',5,0,'MDST-OA11')],
  [fu('CGDD910',5,'甲','M910','国内事业部','国内事业部','张青青+钟佳燕+张燕婷',0,'MDST-OA11')]
 );
 assert.equal(multiOwner.summary[0][C.SUMMARY.indexOf('运营')],'张青青\n钟佳燕\n张燕婷');
 // 多 OA + 多金蝶采购订单号（单行合并与同组跨行汇总）：以金蝶采购订单剩余入库校准，剩余为 0 的采购订单号一律建议履约表删除并保留有效单号
 const multiPoOaMerged=build(
  [po('CGDD012604',0,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',50,50,'MDST-WCBH20260309002'),
   po('CGDD013661',0,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',40,40,'MDST-WCBH20260311009'),
   po('CGDD013662',20,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',30,10,'MDST-WCBH20260312002'),
   po('CGDD013663',30,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',30,0,'MDST-WCBH20260312002')],
  [fu('CGDD012604+CGDD013661+CGDD013662+CGDD013663',50,'甲','M920','国内事业部','国内事业部','张青青',100,'MDST-WCBH20260309002+MDST-WCBH20260311009+MDST-WCBH20260312002')]
 );
 assert.equal(multiPoOaMerged.summaryRecords.length,1);
 assert.deepEqual(multiPoOaMerged.summaryRecords[0].fulfillmentAction.split('\n'),[
  '1. 删除采购订单号：CGDD012604、CGDD013661',
  '2. 保留采购订单号：CGDD013662、CGDD013663'
 ]);
 const multiPoOaSplit=build(
  [po('CGDD012604',0,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',50,50,'MDST-WCBH20260309002'),
   po('CGDD013661',0,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',40,40,'MDST-WCBH20260311009'),
   po('CGDD013662',20,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',30,10,'MDST-WCBH20260312002'),
   po('CGDD013663',30,'甲有限公司','M920','未关闭','正常','国内事业部','张青青',30,0,'MDST-WCBH20260312002')],
  [fu('CGDD012604+CGDD013661',0,'甲','M920','国内事业部','国内事业部','张青青',90,'MDST-WCBH20260309002+MDST-WCBH20260311009+MDST-WCBH20260312002'),
   fu('CGDD013662+CGDD013663',50,'甲','M920','国内事业部','国内事业部','张青青',10,'MDST-WCBH20260309002+MDST-WCBH20260311009+MDST-WCBH20260312002')]
 );
 assert.equal(multiPoOaSplit.summaryRecords.length,1);
 const splitLines=multiPoOaSplit.summaryRecords[0].fulfillmentAction.split('\n');
 assert.equal(splitLines[0],'1. 删除采购订单号：CGDD012604、CGDD013661');
 assert.equal(splitLines[1],'2. 保留采购订单号：CGDD013662、CGDD013663');
 // 单采购订单号（如 CGDD010093 调少归 0 / 无可保留采购订单号）时，建议履约表动作留空，不提示「删除采购订单号（无保留采购订单号）」
 const singleZeroReduce=build(
  [po('CGDD010093',20,'甲有限公司','M921','未关闭','正常','国内事业部','张青青',50,30,'MDST-OA93')],
  [fu('CGDD010093',0,'甲','M921','国内事业部','国内事业部','张青青',50,'MDST-OA93')]
 );
 assert.equal(singleZeroReduce.summaryRecords.length,1);
 assert.equal(singleZeroReduce.summaryRecords[0].fulfillmentAction,'');
 assert.equal(singleZeroReduce.records[0].fulfillmentAction,'');
 assert.equal(singleZeroReduce.orderDetail[0][C.ORDER_DETAIL.indexOf('建议履约表动作')],'');
 // 金蝶采购订单表头为「销售分渠道部」（或事业部自带 * 细分渠道）时，正确读出完整销售分渠道，不误回退为「海外事业一部」
 const poChannelDept=makeBook(
  ['供应商','单据编号','OA备货流程号','事业部','销售分渠道部','运营','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭'],
  [['瑞朗德有限公司','CGDD013153','MDST-WCBH20260109005','海外事业一部','海外事业一部*欧洲部*亚马逊欧盟组','胡鑫敏','1015010069',50,0,50,'未关闭','正常'],
   ['瑞朗德有限公司','CGDD013154','MDST-WCBH20260109006','海外事业一部*欧洲部*亚马逊欧盟组','','胡鑫敏','1015010115',40,0,40,'未关闭','正常']],
  '采购.xlsx'
 );
 const fuChannelDept=source([
  fu('CGDD013153',50,'瑞朗德','1015010069','海外事业一部','海外事业一部*欧洲部*亚马逊欧盟组','胡鑫敏',0,'MDST-WCBH20260109005'),
  fu('CGDD013154',40,'瑞朗德','1015010115','海外事业一部','海外事业一部*欧洲部*亚马逊欧盟组','胡鑫敏',0,'MDST-WCBH20260109006')
 ],'f');
 const resChannelDept=C.build({purchase:poChannelDept,fulfillment:fuChannelDept});
 for(const id of ['CGDD013153','CGDD013154']){
  const rec=resChannelDept.records.find(r=>r.poIds.includes(id));
  assert.equal(rec.status,'一致',id+' 应读取二级销售分渠道并判定一致');
  assert.equal(rec.division,'海外事业一部');
  assert.equal(rec.channel,'海外事业一部*欧洲部');
  assert.equal(rec.action,'');
 }
 // 陈晓霞-回晓玲、汪雨琪-王慕翔 以及 DME BU 均归属全球招商事业部，不再误报事业部／销售分渠道不一致
 const globalInvest=build(
  [po('CGDD931',10,'甲有限公司','M931','未关闭','正常','全球招商事业部','陈晓霞-回晓玲',10,0,'MDST-OA931'),
   po('CGDD932',12,'甲有限公司','M932','未关闭','正常','全球招商事业部','汪雨琪-王慕翔',12,0,'MDST-OA932'),
   po('CGDD933',15,'甲有限公司','M933','未关闭','正常','全球招商事业部','某运营',15,0,'MDST-OA933')],
  [fu('CGDD931',10,'甲','M931','DME BU','DME BU','回晓玲',0,'MDST-OA931'),
   fu('CGDD932',12,'甲','M932','其他旧部','其他旧渠道','王慕翔',0,'MDST-OA932'),
   fu('CGDD933',15,'甲','M933','DME BU事业部','DME BU','某运营',0,'MDST-OA933')]
 );
 for(const code of ['M931','M932','M933']){
  const rec=globalInvest.records.find(r=>r.code===code);
  assert.equal(rec.status,'一致',code+' 应归属全球招商事业部并判定一致');
  assert.equal(rec.division,'全球招商事业部');
  assert.equal(rec.channel,'全球招商事业部');
  assert.equal(rec.action,'');
 }
 // 履约表填了采购订单号但金蝶未查到／全部已关闭／带中文后缀（如 CGDD013030-待关闭）时，核对结果「金蝶订单号」列回退展示履约采购订单号，不出现空白
 const poDisplayFallback=build(
  [po('CGDD010810',0,'优乐步有限公司','1002030096','已关闭','业务关闭','海外事业一部','范俊',253,253,'MDST-WCBH20260306001'),
   po('CGDD013030',50,'迈锐有限公司','1015010072','未关闭','正常','海外事业二部','钟佳燕',50,0,'MDST-WCBH20260512002')],
  [fu('CGDD010810',10,'优乐步','1002030096','海外事业一部','海外事业一部*欧洲部','范俊',243,'MDST-WCBH20260306001'),
   fu('CGDD012654',50,'优乐步','1002030113','海外事业二部','海外事业二部','钟佳燕',0,'MDST-WCBH20260512002'),
   fu('CGDD013030-待关闭',50,'迈锐','1015010072','海外事业二部','海外事业二部','钟佳燕',0,'MDST-WCBH20260512002')]
 );
 const poColIdx=C.SUMMARY.indexOf('金蝶订单号'),codeColIdx=C.SUMMARY.indexOf('物料编码');
 assert.equal(poDisplayFallback.summary.find(r=>r[codeColIdx]==='1002030096')[poColIdx],'CGDD010810','已关闭金蝶单回退显示履约采购订单号');
 assert.equal(poDisplayFallback.summary.find(r=>r[codeColIdx]==='1002030113')[poColIdx],'CGDD012654','仅履约未查到金蝶单时回退显示履约采购订单号');
 assert.equal(poDisplayFallback.summary.find(r=>r[codeColIdx]==='1015010072')[poColIdx],'CGDD013030','带中文备注的采购订单号应正常提取并匹配');
 assert.equal(poDisplayFallback.records.find(r=>r.code==='1015010072').status,'一致');
 // 同简称对应两家供应商（如「广州足步」对应两家全称）：逐行按采购订单号精确对应准确供应商全称，读出 CGDD014483 剩余入库 50 且保留各自供应商全称不合并
 const twoSupDir=makeBook(['供应商名称','供应商简称'],[['广州市足步医疗器械有限公司','广州足步'],['广州足步智能科技有限公司','广州足步']],'名录.xlsx');
 for(const directory of [null,twoSupDir]){
  const twoSupRes=build(
   [po('CGDD011687',40,'广州市足步医疗器械有限公司','1002030089','未关闭','正常','海外事业一部','范俊',60,20,'MDST-WCBH20260306001'),
    po('CGDD014483',50,'广州足步智能科技有限公司','1002030089','未关闭','正常','海外事业二部','钟佳燕',50,0,'MDST-WCBH20260512002')],
   [fu('CGDD011687',40,'广州足步','1002030089','海外事业一部','海外事业一部*欧洲部','范俊',20,'MDST-WCBH20260306001'),
    fu('CGDD014483',50,'广州足步','1002030089','海外事业二部','海外事业二部','钟佳燕',0,'MDST-WCBH20260512002')],
   {directory}
  );
  assert.equal(twoSupRes.choices.length,0,'两行均按单据编号精确确定唯一供应商全称，不应再卡在供应商待确认');
  const rec4483=twoSupRes.summaryRecords.find(r=>r.poIds.includes('CGDD014483'));
  const rec1687=twoSupRes.summaryRecords.find(r=>r.poIds.includes('CGDD011687'));
  assert.equal(rec4483.status,'一致');
  assert.equal(rec4483.pqty,50);
  assert.equal(rec4483.fqty,50);
  assert.equal(rec4483.supplierName,'广州足步智能科技有限公司','同简称对应多家公司时应展示准确供应商全称');
  assert.equal(rec1687.status,'一致');
  assert.equal(rec1687.pqty,40);
  assert.equal(rec1687.supplierName,'广州市足步医疗器械有限公司');
 }
 // 「广州足步」与「足步」互为同一供应商：即使名录分别绑定两家全称或仅录了「足步」，也能按 CGDD014483 准确读出金蝶剩余入库 50
 const splitAliasDir=makeBook(['供应商名称','供应商简称'],[['广州市足步医疗器械有限公司','广州足步'],['广东足步智能科技有限公司','足步']],'名录.xlsx');
 const singleAliasDir=makeBook(['供应商名称','供应商简称'],[['广东足步智能科技有限公司','足步']],'名录.xlsx');
 for(const directory of [splitAliasDir,singleAliasDir]){
  const zubuRes=build(
   [po('CGDD014483',50,'广东足步智能科技有限公司','1002030089','未关闭','正常','海外事业二部','钟佳燕',50,0,'MDST-WCBH20260512002')],
   [fu('CGDD014483',50,'广州足步','1002030089','海外事业二部','海外事业二部','钟佳燕',0,'MDST-WCBH20260512002')],
   {directory}
  );
  const rec=zubuRes.summaryRecords.find(r=>r.poIds.includes('CGDD014483'));
  assert.equal(rec.status,'一致');
  assert.equal(rec.pqty,50);
  assert.equal(rec.fqty,50);
  assert.equal(rec.difference,0);
 }
 // 「永康市冰岚科技有限公司」与「冰岚」是一家：任何名录配置下均完整匹配、0 丢行，且搜索索引同时支持全称和简称检索
 const binglanDir=makeBook(['供应商名称','供应商简称'],[['永康市冰岚科技有限公司','冰岚']],'名录.xlsx');
 for(const directory of [null,binglanDir]){
  const blRes=build(
   [po('CGDD012573',30,'永康市冰岚科技有限公司','1010010231','未关闭','正常','海外事业一部','富晓霞',30,0,'MDST-WCBH20260514002'),
    po('CGDD012573',20,'永康市冰岚科技有限公司','1010010232','未关闭','正常','海外事业一部','富晓霞',20,0,'MDST-WCBH20260514002')],
   [fu('CGDD012573',30,'冰岚','1010010231','海外事业一部','海外事业一部*欧洲部','富晓霞',0,'MDST-WCBH20260514002'),
    fu('CGDD012573',20,'冰岚','1010010232','海外事业一部','海外事业一部*欧洲部','富晓霞',0,'MDST-WCBH20260514002')],
   {directory}
  );
  assert.equal(blRes.stats.coveredFulfillmentRows,2,'履约行 100% 覆盖不漏行');
  assert.equal(blRes.stats.coveredOpenPurchaseRows,2,'未关闭采购行 100% 覆盖不漏行');
  assert.equal(blRes.summaryRecords.length,2);
  assert(blRes.summaryRecords.every(r=>r.status==='一致'));
  assert(blRes.summarySearch.every(s=>s.includes('永康市冰岚科技有限公司')&&s.includes('冰岚')),'搜索索引同时包含全称与简称');
 }
 // 「耐心（千喜）」与「耐心」「浙江耐心医疗器械有限公司」是一家，且任意带括号简称（如「星辰（老厂）」）均能通过去括号及采购订单号精准匹配金蝶数据不漏行
 const naixinDirOnlyShort=makeBook(['供应商名称','供应商简称'],[['浙江耐心医疗器械有限公司','耐心'],['宁波星辰医疗有限公司','星辰']],'名录.xlsx');
 const naixinDirWrongBind=makeBook(['供应商名称','供应商简称'],[['浙江千喜车业有限公司','耐心（千喜）'],['浙江耐心医疗器械有限公司','耐心']],'名录.xlsx');
 for(const directory of [null,naixinDirOnlyShort,naixinDirWrongBind]){
  const nxRes=build(
   [po('CGDD015650',3,'浙江耐心医疗器械有限公司','1002060036','未关闭','正常','全球招商二部','李佳',3,0,'MDST-WCBH20261103001'),
    po('CGDD015651',8,'宁波星辰医疗有限公司','1002060037','未关闭','正常','国内事业部','甲',8,0,'MDST-WCBH20261103002')],
   [fu('CGDD015650',3,'耐心（千喜）','1002060036','全球招商二部','全球招商二部','李佳',0,'MDST-WCBH20261103001'),
    fu('CGDD015651',8,'星辰（老厂）','1002060037','国内事业部','国内事业部','甲',0,'MDST-WCBH20261103002')],
   {directory}
  );
  const r650=nxRes.summaryRecords.find(r=>r.displayPoIds.includes('CGDD015650'));
  const r651=nxRes.summaryRecords.find(r=>r.displayPoIds.includes('CGDD015651'));
  assert.equal(r650.status,'一致');
  assert.equal(r650.pqty,3);
  assert.equal(r650.fqty,3);
  assert.equal(r651.status,'一致');
  assert.equal(r651.pqty,8);
  assert.equal(r651.fqty,8);
 }
 // 供应商「康之源」（含全称含康之源）的数量差异核对结果归为「委外订单」，一致项仍保持「一致」
 const kzyRes=build(
  [po('CGDD940',10,'浙江康之源医疗器械有限公司','1003130005','未关闭','正常','国内事业部','贺慧',10,0,'MDST-WCBH20261013001'),
   po('CGDD941',20,'浙江康之源医疗器械有限公司','1003130004','未关闭','正常','国内事业部','贺慧',20,0,'MDST-WCBH20261013002')],
  [fu('CGDD940',115,'康之源','1003130005','国内事业部','国内事业部','贺慧',0,'MDST-WCBH20261013001'),
   fu('',683,'康之源','1003100033','国内事业部','国内事业部','贺慧',0,''),
   fu('CGDD941',20,'康之源','1003130004','国内事业部','国内事业部','贺慧',0,'MDST-WCBH20261013002')]
 );
 assert.equal(kzyRes.summaryRecords.find(r=>r.code==='1003130005').status,'委外订单');
 assert.equal(kzyRes.summaryRecords.find(r=>r.code==='1003100033').status,'委外订单');
 assert.equal(kzyRes.summaryRecords.find(r=>r.code==='1003130004').status,'一致');
 assert.equal(kzyRes.stats.outsourceOrderCount,2);
 assert.equal(kzyRes.stats.diffCount,0);
 // 履约表采购订单号笔误（如 CGDD014999 vs 金蝶 CGDD014998），但同 OA + 同物料 + 同供应商在金蝶查到未占用单据且数量一致 => 自动按 OA 关联并标「单号有误」强校验提醒，金蝶免改数量
 const oaFallbackRes=build(
  [po('CGDD014998',7,'甲有限公司','1822070090','未关闭','正常','国内事业部','甲',250,243,'MDST-WCBH20260914001')],
  [fu('CGDD014999',7,'甲','1822070090','国内事业部','国内事业部','甲',243,'MDST-WCBH20260914001')]
 );
 assert.equal(oaFallbackRes.summaryRecords.length,1);
 const fbRec=oaFallbackRes.summaryRecords[0];
 assert.equal(fbRec.status,'单号有误');
 assert.equal(oaFallbackRes.stats.wrongPoCount,1);
 assert.equal(oaFallbackRes.stats.diffCount,0);
 assert.equal(fbRec.pqty,7);
 assert.equal(fbRec.fqty,7);
 assert.equal(fbRec.difference,0);
 assert.deepEqual(fbRec.displayPoIds,['CGDD014998']);
 assert.equal(fbRec.action,'');
 assert.equal(oaFallbackRes.detail[0][ORDER.有效未交付数量],'');
 assert.equal(fbRec.fulfillmentAction,'1. 履约采购订单号填写有误：请将 CGDD014999 修正为 CGDD014998（按同OA号 MDST-WCBH20260914001 校验）');
 // 多行共享已关闭／0剩余／空剩余旧单（CGDD004824、CGDD010983）且有效单 CGDD011660 与履约数量一致 => 不误判重叠与数量差异
 const sharedClosedRes=build(
  [po('CGDD004824',0,'甲有限公司','M950','已关闭','业务关闭','国内事业部','甲',50,50,'MDST-OA950'),
   po('CGDD010983','','甲有限公司','M950','未关闭','正常','国内事业部','甲',30,30,'MDST-OA950'),
   po('CGDD011660',15,'甲有限公司','M950','未关闭','正常','国内事业部','甲',25,10,'MDST-OA950')],
  [fu('CGDD004824+CGDD010983+CGDD011660',15,'甲','M950','国内事业部','国内事业部','甲',90,'MDST-OA950'),
   fu('CGDD004824+CGDD010983',0,'甲','M950','国内事业部','国内事业部','甲',80,'MDST-OA950')]
 );
 assert.equal(sharedClosedRes.summaryRecords.length,1);
 assert.equal(sharedClosedRes.summaryRecords[0].status,'一致');
 assert.equal(sharedClosedRes.summaryRecords[0].pqty,15);
 assert.equal(sharedClosedRes.summaryRecords[0].fqty,15);
 assert.equal(sharedClosedRes.summaryRecords[0].difference,0);
 assert.equal(sharedClosedRes.stats.diffCount,0);
 // 同组内两行共享同一张有剩余数量的在途单，但组内去重后金蝶剩余总计与履约总计一致 => 汇总核对结果判「一致」
 const groupSelfOverlap=build(
  [po('CGDD004824',10,'甲有限公司','M951','未关闭','正常','国内事业部','甲',20,10,'MDST-OA951'),
   po('CGDD010983',5,'甲有限公司','M951','未关闭','正常','国内事业部','甲',10,5,'MDST-OA951'),
   po('CGDD011660',15,'甲有限公司','M951','未关闭','正常','国内事业部','甲',25,10,'MDST-OA951')],
  [fu('CGDD004824+CGDD010983+CGDD011660',20,'甲','M951','国内事业部','国内事业部','甲',0,'MDST-OA951'),
   fu('CGDD004824+CGDD010983',10,'甲','M951','国内事业部','国内事业部','甲',0,'MDST-OA951')]
 );
 assert.equal(groupSelfOverlap.summaryRecords.length,1);
 assert.equal(groupSelfOverlap.summaryRecords[0].status,'一致');
 assert.equal(groupSelfOverlap.summaryRecords[0].pqty,30);
 assert.equal(groupSelfOverlap.summaryRecords[0].fqty,30);
 assert.equal(groupSelfOverlap.summaryRecords[0].difference,0);
 // 历史订单无采购订单号且无标准 OA 号（如邢芳芳 1007010382、1007010384）：按核心维度关联金蝶无 OA 未关闭采购单，数量一致时判「一致」而非「数量差异」
 const histRes=build(
  [po('CGDD008001',20,'卓瑞有限公司','1007010382','未关闭','正常','国内事业部','无',50,30,''),
   po('CGDD008002',21,'卓瑞有限公司','1007010382','未关闭','正常','国内事业部','无',30,9,''),
   po('CGDD008003',187,'卓瑞有限公司','1007010384','未关闭','正常','国内事业部','无',200,13,'')],
  [fu('',41,'卓瑞','1007010382','国内事业部','国内事业部','无',0,'sku汇总未交付数量'),
   fu('',187,'卓瑞','1007010384','国内事业部','国内事业部','无',0,'sku汇总未交付数量')]
 );
 for(const [code,qty] of [['1007010382',41],['1007010384',187]]){
  const rec=histRes.summaryRecords.find(r=>r.code===code);
  assert.equal(rec.status,'一致',code+' 数量无差额应判定为一致');
  assert.equal(rec.pqty,qty);
  assert.equal(rec.fqty,qty);
  assert.equal(rec.difference,0);
  assert.equal(rec.action,'');
 }
 assert.equal(histRes.stats.diffCount,0);
 // 多 OA 备货流程号用换行、空格或无分隔符粘连时，不吞掉下一个单号开头的 MDST，能完整拆出全部 OA 号
 for(const rawOa of [
  'MDST-WCBH20260708001\nMDST-WCBH20260709002',
  'MDST-WCBH20260708001 MDST-WCBH20260709002',
  'MDST-WCBH20260708001MDST-WCBH20260709002'
 ]){
  const oaSplitRes=build(
   [po('CGDD960',10,'甲有限公司','M960','未关闭','正常','国内事业部','甲',10,0,'MDST-WCBH20260708001+MDST-WCBH20260709002')],
   [fu('CGDD960',10,'甲','M960','国内事业部','国内事业部','甲',0,rawOa)]
  );
  assert.equal(oaSplitRes.summaryRecords[0].status,'一致');
  assert.equal(oaSplitRes.summary[0][C.SUMMARY.indexOf('OA备货流程号')],'MDST-WCBH20260708001\nMDST-WCBH20260709002');
 }
 // 同核对维度下多子单汇总后「金蝶剩余入库数量 = 履约未交付数量」（含额外剩余入库空单、已关闭单+仅采购、部分匹配+仅采购、一正一负抵消）=> 差额为 0 且核对结果不为「数量差异」
 {
  const sameOrgOrders=[
    po('CGDD008101',41,'卓瑞有限公司','1007010382','未关闭','正常','国内事业部','无',50,9,''),
    po('CGDD008102','','卓瑞有限公司','1007010382','未关闭','正常','国内事业部','无',10,10,''),
    po('CGDD008201',0,'卓瑞有限公司','1007010384','已关闭','业务关闭','国内事业部','无',100,100,''),
    po('CGDD008202',187,'卓瑞有限公司','1007010384','未关闭','正常','国内事业部','无',200,13,''),
    po('CGDD008301',20,'卓瑞有限公司','M970','未关闭','正常','国内事业部','无',20,0,'MDST-OA970'),
    po('CGDD008302',21,'卓瑞有限公司','M970','未关闭','正常','国内事业部','无',21,0,'MDST-OA970'),
    po('CGDD008401',10,'卓瑞有限公司','M971','未关闭','正常','国内事业部','无',10,0,'MDST-OA971'),
    po('CGDD008402',31,'卓瑞有限公司','M971','未关闭','正常','国内事业部','无',31,0,'MDST-OA971')
  ];
  const zeroSummaryRes=build(sameOrgOrders,
   [fu('CGDD008101',41,'卓瑞','1007010382','国内事业部','国内事业部','无',0,''),
    fu('CGDD008201',187,'卓瑞','1007010384','国内事业部','国内事业部','无',0,''),
    fu('CGDD008301',41,'卓瑞','M970','国内事业部','国内事业部','无',0,'MDST-OA970'),
    fu('CGDD008401',20,'卓瑞','M971','国内事业部','国内事业部','无',0,'MDST-OA971'),
    fu('CGDD008402',21,'卓瑞','M971','国内事业部','国内事业部','无',0,'MDST-OA971')],
   {purchase:makeBook([...ph,'采购组织'],sameOrgOrders.map(row=>[...row,'甲主体']))}
  );
  for(const [code,qty] of [['1007010382',41],['1007010384',187],['M970',41],['M971',41]]){
   const rec=zeroSummaryRes.summaryRecords.find(r=>r.code===code);
   assert.equal(rec.status,'一致',code+' 汇总金蝶剩余入库=履约未交付时不应为数量差异');
   assert.equal(rec.pqty,qty);
   assert.equal(rec.fqty,qty);
   assert.equal(rec.difference,0);
  }
  assert.equal(zeroSummaryRes.summaryRecords.find(r=>r.code==='1007010384').action,'','已关闭补单+仅采购抵消时不再同时建议新建和减为0');
  assert.doesNotMatch(zeroSummaryRes.summaryRecords.find(r=>r.code==='1007010384').fulfillmentAction,updateNewOrder);
 }
 // 全面防线：空白剩余+仅履约、跨组外部重叠、浮点误差等任何组合下，绝不允许出现「差额为 0 或 金蝶剩余入库=履约未交付」却仍判「数量差异／委外订单」
 {
  // 1) 同组 10 件已全部入库，另有 10 件履约需求，已入库行不再提供余量
  const blankPlusFu=build(
   [po('CGDD013643','','凯普威有限公司','1007010761','未关闭','正常','海外事业一部','王青萍',10,10,'MDST-WCBH20260313003')],
   [fu('CGDD013643',0,'凯普威','1007010761','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-WCBH20260313003'),
    fu('CGDD999999',10,'凯普威','1007010761','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-WCBH20260313003')]
  );
  const bfRec=blankPlusFu.summaryRecords.find(r=>r.code==='1007010761');
  assert.equal(bfRec.status,'数量差异');
  assert.equal(bfRec.pqty,null);
  assert.equal(bfRec.fqty,10);
  assert.equal(bfRec.difference,10,'已确认全部入库不能再抵扣');

  // 2) 跨组外部重叠组内同时存在其他采购单 => 外部重叠组 pqty 与 difference 必须置空，不伪造「金蝶剩余=履约未交付」却判数量差异
  const extOverlap=build(
   [po('CGDD013643',10,'凯普威有限公司','1007010764','未关闭','正常','海外事业一部','王青萍',50,40,'MDST-OA1'),
    po('CGDD013644',20,'凯普威有限公司','1007010764','未关闭','正常','海外事业一部','王青萍',50,30,'MDST-OA2')],
   [fu('CGDD013643',10,'凯普威','1007010764','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-OA1'),
    fu('CGDD013643',20,'凯普威','1007010764','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-OA2')]
  );
  for(const r of extOverlap.summaryRecords){
   assert(!(r.status==='数量差异'&&(r.difference===0||(r.pqty!==null&&r.fqty!==null&&r.pqty===r.fqty))),'外部重叠不得出现差额为0或双边相等的数量差异');
  }

  // 3) 浮点相加 0.1 + 0.2 === 0.3 不因精度残差误判数量差异
  const floatRes=build(
   [po('CGDD013645',0.1,'凯普威有限公司','1007010761','未关闭','正常','海外事业一部','王青萍',0.1,0,'MDST-OA-FLT'),
    po('CGDD013646',0.2,'凯普威有限公司','1007010761','未关闭','正常','海外事业一部','王青萍',0.2,0,'MDST-OA-FLT')],
   [fu('CGDD013645+CGDD013646',0.3,'凯普威','1007010761','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-OA-FLT')]
  );
  assert.equal(floatRes.summaryRecords[0].status,'一致');
  assert.equal(floatRes.summaryRecords[0].difference,0);

  // 4) 同单同物料同时存在数值未关闭行与剩余入库空行（如 CGDD010866-1007010742），仍正常生成完整整单建议；且余量全部取消时提示行终止
  const termRes=build(
   [po('CGDD010866',50,'锐世迈有限公司','1007010742','未关闭','正常','海外事业一部','王青萍',50,0,'MDST-WCBH20260313003'),
    po('CGDD010866','','锐世迈有限公司','1007010742','未关闭','正常','海外事业一部','王青萍',10,10,'MDST-WCBH20260313003'),
    po('CGDD010866',10,'锐世迈有限公司','1007010750','未关闭','正常','海外事业一部','王青萍',10,0,'MDST-WCBH20260313003'),
    po('CGDD010867',25,'锐世迈有限公司','1007010751','未关闭','正常','海外事业一部','王青萍',25,0,'MDST-WCBH20260313004')],
   [fu('CGDD010866',20,'锐世迈','1007010742','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-WCBH20260313003'),
    fu('CGDD010866',0,'锐世迈','1007010750','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-WCBH20260313003'),
    fu('CGDD010867',0,'锐世迈','1007010751','海外事业一部','海外事业一部*欧洲部','王青萍',0,'MDST-WCBH20260313004')]
  );
  const r742=termRes.summaryRecords.find(r=>r.code==='1007010742');
  assert.equal(r742.status,'数量差异');
  assert.match(r742.action,/1007010750.*行终止（剩余10→0）.*1007010742.*50→20/s);
  assert.equal(termRes.summaryRecords.find(r=>r.code==='1007010750').action,'');
  assert.equal(termRes.records.find(r=>r.code==='1007010742').action,[
   '1. 【CGDD010866】整单方案：1条行终止，另1条下推金蝶变更单',
   '   · 1007010750（同单）：采购订单内第3行（累计入库0），原采购数量10，行终止（剩余10→0）',
   '   · 1007010742（本行）：变更单第1行（累计入库0），先核实关联数量≤20，再将原采购数量50改为20，剩余入库数量为20'
  ].join('\n'));
  const r751=termRes.summaryRecords.find(r=>r.code==='1007010751');
  assert.equal(r751.action,'1. 【CGDD010867】建议整单关闭（整单剩余入库25件，1行拟终止合计25件）');
  assert.equal(termRes.records.find(r=>r.code==='1007010751').action,[
   '1. 【CGDD010867】整单方案：行终止',
   '   · 1007010751（本行）：采购订单内第1行（累计入库0），原采购数量25，行终止（剩余25→0）'
  ].join('\n'));

  // 5) 300 组确定性随机组合不变量守护：summaryRecords / records / orderDetail 全视图绝不出现「差额为0或双边相等」的「数量差异／委外订单」、有金蝶余量的数量差异应有动作，空余量不列无操作说明、不出现「原采购数量X改为0」
  let seed=20261220;
  const rnd=()=>{seed=(seed*1664525+1013904223)>>>0;return seed/4294967296;};
  const pick=arr=>arr[Math.floor(rnd()*arr.length)];
  const diffCol=C.ORDER_DETAIL.indexOf('需调整差额');
  for(let t=0;t<1800;t++){
   const pos=[],fus=[];
   const poIds=['CGDD1','CGDD2','CGDD3','CGDD4'];
   const oas=['','MDST-OA1','MDST-OA2'];
   const qtys=[0,0.1,0.2,0.3,10,20,30,''];
   const [poSup,fuSup]=pick([['凯普威有限公司','凯普威'],['浙江康之源医疗器械有限公司','康之源']]);
   const ch=pick(['海外事业一部','国内事业部','大合同']);
   const pc=1+Math.floor(rnd()*4),fc=1+Math.floor(rnd()*4);
   for(let i=0;i<pc;i++){
    const q=pick(qtys);
    const oq=typeof q==='number'?q+pick([0,10]):50;
    pos.push(po(poIds[i],q,poSup,'1007010761',pick(['未关闭','未关闭','已关闭']),pick(['正常','业务关闭']),ch,'王青萍',oq,typeof q==='number'?oq-q:20,pick(oas)));
   }
   for(let i=0;i<fc;i++)fus.push(fu(pick(['','CGDD1','CGDD2','CGDD1+CGDD2','CGDD2+CGDD3','CGDD9']),pick([0,0.1,0.2,0.3,10,20,30]),fuSup,'1007010761',ch,ch===divisionOne?'海外事业一部*欧洲部':ch,'王青萍',0,pick(oas)));
   const fuzzRes=build(pos,fus);
   assert.equal(fuzzRes.canExport,true);
   assert.doesNotMatch(actions(fuzzRes),/履约一致|保留原单不动|不处理|保持不变|无需变更/);
   for(const r of fuzzRes.summaryRecords){
    assert(!((r.status==='数量差异'||r.status==='委外订单')&&(r.difference===0||(r.pqty!==null&&r.fqty!==null&&r.pqty===r.fqty)||(r.pqty===null&&r.fqty===null))),`summary 违反零差额或双空不变量(trial ${t})`);
    assert(!(r.difference===0&&r.pqty!==null&&r.fqty!==null&&r.pqty!==r.fqty),`summary 差额与双边数量矛盾(trial ${t})`);
    if(r.status==='数量差异'&&r.pqty!==null&&!r.action.trim())assert.match(r.fulfillmentAction,/查漏|剩余入库数量为空.*重新导出/,`summary 有金蝶余量的数量差异应有调整或查漏动作(trial ${t})`);
    assert(!/原采购数量\d+(?:\.\d+)?改为0(?:[^\d.]|$)/.test(r.action||''),`summary 不应出现原采购数量改为0(trial ${t})`);
   }
   for(const r of fuzzRes.records){
    assert(!((r.status==='数量差异'||r.status==='委外订单')&&(r.difference===0||(r.pqty!==null&&r.fqty!==null&&r.pqty===r.fqty))),`record 违反零差额不变量(trial ${t})`);
    assert(!/原采购数量\d+(?:\.\d+)?改为0(?:[^\d.]|$)/.test(r.action||''),`record 不应出现原采购数量改为0(trial ${t})`);
   }
   for(const row of fuzzRes.orderDetail){
    if(row[diffCol]<0){
     const [ordered,received,remaining]=row.slice(ORDER.采购数量,ORDER.剩余入库数量+1);
     assert(remaining>0&&-row[diffCol]<=remaining,`调减量超过本行剩余入库数量(trial ${t})`);
     assert(ordered+row[diffCol]>=received-1e-9,`调后采购量低于本行累计入库数量(trial ${t})`);
    }
    assert(!((row[0]==='数量差异'||row[0]==='委外订单')&&row[diffCol]===0),`orderDetail 违反零差额不变量(trial ${t})`);
   }
  }
 }
 const dir=makeBook(['供应商名称','供应商简称'],[['甲有限公司','同简称'],['乙有限公司','同简称']],'名录.xlsx');
 assert.equal(C.supplierDirectory(dir).warnings.length,1);
 assert.throws(()=>C.number('474套左右'),/明确数值/);assert.equal(C.number('1,245'),1245);
});
test('金蝶「业务终止」状态：只要业务终止=业务终止，未交付一律按0计且视同已完结不参与在途调单',()=>{
 const pBook=makeBook(
  ['单据编号','OA备货流程号','事业部','运营','供应商','物料编码','采购数量','累计入库数量','剩余入库数量','关闭状态','业务关闭','业务终止'],
  [
   // 1) 未关闭 + 正常 + 业务终止，履约无记录 => 有效剩余=0，视同已完结，不进「仅采购」也不进 orderDetail
   ['CGDDT1','MDST-OAT1','国内事业部','甲','甲有限公司','MT01',50,10,40,'未关闭','正常','业务终止'],
   // 2) 未关闭 + 业务关闭 + 业务终止，履约也为0 => 双零结案
   ['CGDDT2','MDST-OAT2','国内事业部','甲','甲有限公司','MT02',30,10,20,'未关闭','业务关闭','业务终止'],
   // 3) 多单合并：CGDDT3(未关闭+正常+业务终止) + CGDDT4(未关闭+正常+正常, 剩15)，履约=15 => 一致且建议履约删掉已终止单 CGDDT3
   ['CGDDT3','MDST-OAT3','国内事业部','甲','甲有限公司','MT03',20,0,20,'未关闭','正常','业务终止'],
   ['CGDDT4','MDST-OAT3','国内事业部','甲','甲有限公司','MT03',20,5,15,'未关闭','正常','正常'],
   // 4) 履约仍有未交付12，但唯一金蝶单已业务终止 => 数量差异，金蝶有效剩余=0，原行反终止恢复12件
   ['CGDDT5','MDST-OAT5','国内事业部','甲','甲有限公司','MT05',20,8,12,'未关闭','正常','业务终止'],
   // 5) 业务终止列为非法值 => 信息异常
   ['CGDDT6','MDST-OAT6','国内事业部','甲','甲有限公司','MT06',10,0,10,'未关闭','正常','已作废']
  ],
  '采购含业务终止.xlsx'
 );
 const fBook=source([
  fu('CGDDT2',0,'甲','MT02','国内事业部','国内事业部','甲',10,'MDST-OAT2'),
  fu('CGDDT3+CGDDT4',15,'甲','MT03','国内事业部','国内事业部','甲',5,'MDST-OAT3'),
  fu('CGDDT5',12,'甲','MT05','国内事业部','国内事业部','甲',8,'MDST-OAT5'),
  fu('CGDDT6',10,'甲','MT06','国内事业部','国内事业部','甲',0,'MDST-OAT6')
 ],'f');
 const res=C.build({purchase:pBook,fulfillment:fBook});
 assert.equal(res.summaryRecords.find(r=>r.code==='MT01'),undefined,'已业务终止且履约无记录的单据不作为仅采购差异出现');
 assert.equal(res.summaryRecords.find(r=>r.code==='MT02'),undefined);
 const r2=res.records.find(r=>r.code==='MT02');
 assert.equal(r2.status,'一致');assert.equal(r2.pqty,0);assert.equal(r2.fqty,0);assert.equal(r2.difference,0);assert.equal(r2.action,'');
 const r3=res.summaryRecords.find(r=>r.code==='MT03');
 assert.equal(r3.status,'一致');assert.equal(r3.pqty,15);assert.equal(r3.fqty,15);assert.equal(r3.difference,0);
 assert.deepEqual(r3.poIds,['CGDDT4']);
 assert.equal(r3.action,'');
 assert.equal(res.detail.find(row=>row[DIFF.物料编码]==='MT03').at(-3),'');
 assert.match(r3.fulfillmentAction,/删除采购订单号：CGDDT3/);
 assert.match(r3.fulfillmentAction,/保留采购订单号：CGDDT4/);
 const r5=res.summaryRecords.find(r=>r.code==='MT05');
 assert.equal(r5.status,'数量差异');assert.equal(r5.pqty,0);assert.equal(r5.fqty,12);assert.equal(r5.difference,12);
 assert.match(r5.action,/CGDDT5 采购订单内第1行（12件），对上述行执行反终止，恢复在途12件/);
 assert.match(r5.fulfillmentAction,/反终止后保留原采购订单号CGDDT5/);
 assert.doesNotMatch(r5.action+r5.fulfillmentAction,/新建/);
 const r6=res.summaryRecords.find(r=>r.code==='MT06');
 assert.equal(r6.status,'信息异常');assert.match(r6.action,/业务终止为空或不是正常／业务终止/);
 // orderDetail 只含未关闭且未终止的行（CGDDT4 与非法值行 CGDDT6），不含已业务终止行 CGDDT1/2/3/5
 const odIds=res.orderDetail.map(row=>row[C.ORDER_DETAIL.indexOf('单据编号')]);
 assert(odIds.includes('CGDDT4'));
 for(const termId of ['CGDDT1','CGDDT2','CGDDT3','CGDDT5'])assert(!odIds.includes(termId),termId+' 已业务终止不应出现在待调金蝶订单明细');
 assert.equal(res.orderDetail.find(row=>row[C.ORDER_DETAIL.indexOf('单据编号')]==='CGDDT4')[C.ORDER_DETAIL.indexOf('业务终止')],'正常');
 assert.equal(res.stats.terminated,4);
 assert.equal(res.stats.stateCounts['业务终止'],4);
 assert.equal(C.poStateInfo('未关闭','正常','业务终止').isClosed,true);
 assert.equal(C.poStateInfo('未关闭','正常','业务终止').label,'未关闭+正常+业务终止');
});
test('履约未交付数量为空或 0 且金蝶剩余入库有数量时，跟单员显示为「仅金蝶有」',()=>{
 const res=build(
  [
   po('CGDDK1',25,'甲有限公司','MK01','未关闭','正常','国内事业部','甲',25,0,'MDST-OAK1'), // 仅金蝶有(履约无记录)
   po('CGDDK2',15,'甲有限公司','MK02','未关闭','正常','国内事业部','甲',20,5,'MDST-OAK2'), // 履约未交付=0，金蝶剩15
   po('CGDDK3',0,'甲有限公司','MK03','未关闭','正常','国内事业部','甲',10,10,'MDST-OAK3'), // 有跟单员的双零记录也结案
   po('CGDDK4',12,'甲有限公司','MK04','未关闭','正常','国内事业部','甲',20,8,'MDST-OAK4')  // 履约有数量10，保留原跟单员
  ],
  [
   fu('CGDDK2',0,'甲','MK02','国内事业部','国内事业部','甲',5,'MDST-OAK2'),
   fu('CGDDK3',0,'甲','MK03','国内事业部','国内事业部','甲',10,'MDST-OAK3'),
   fu('CGDDK4',10,'甲','MK04','国内事业部','国内事业部','甲',8,'MDST-OAK4')
  ]
 );
 const byCode=code=>res.summaryRecords.find(r=>r.code===code);
 assert.equal(byCode('MK01').merchandiser,'仅金蝶有');
 assert.equal(byCode('MK02').merchandiser,'仅金蝶有');
 assert.equal(byCode('MK03'),undefined);
 assert.equal(res.records.find(r=>r.code==='MK03').merchandiser,'徐英');
 assert.equal(byCode('MK04').merchandiser,'徐英');
 const odMerch=code=>res.orderDetail.find(row=>row[C.ORDER_DETAIL.indexOf('物料编码')]===code)[C.ORDER_DETAIL.indexOf('跟单员')];
 assert.equal(odMerch('MK01'),'仅金蝶有');
 assert.equal(odMerch('MK02'),'仅金蝶有');
 assert.equal(odMerch('MK04'),'徐英');
});
module.exports={source,po,fu,makeBook};

test('三张核对表紧跟跟单员展示金蝶创建人和采购日期，按显示的单号逐一对应',()=>{
 const purchase=makeBook([...ph,'创建人','创建时间','采购日期'],[
  [...po('CGDD2',3),'采购乙','2025/12/01',45292.375],
  [...po('CGDD1',1),'采购甲','2024/01/01 08:20:30','2025/12/01'],
  [...po('CGDD1',1),'采购甲','2024/01/01 08:20:30','2025年12月1日']
 ]);
 const r=C.build({purchase,fulfillment:source([fu('CGDD1+CGDD2',6)],'f')});
 for(const [headers,rows] of [[C.SUMMARY,r.summary],[C.DETAIL,r.detail],[C.ORDER_DETAIL,r.orderDetail]]){
  const start=headers.indexOf('跟单员')+1;
  assert.deepEqual(headers.slice(start,start+2),['金蝶创建人','采购日期']);
  assert.ok(!headers.includes('创建时间'));
  assert.equal(rows.length,headers===C.ORDER_DETAIL?3:1);
  for(const row of rows){
   assert.equal(row.length,headers.length);
   const ids=row[headers.indexOf(headers===C.ORDER_DETAIL?'单据编号':'金蝶订单号')].split('\n');
   assert.equal(row[start],ids.map(id=>id==='CGDD1'?'采购甲':'采购乙').join('\n'));
   assert.equal(row[start+1],ids.map(id=>id==='CGDD1'?'2025-12-01':'2024-01-01').join('\n'));
  }
 }
});

test('采购日期缺列、无效、为空或没有对应采购单时保持空白，不取创建时间或履约同名字段',()=>{
 const fulfillment=source([fu('CGDD1',4)],'f');
 X.utils.sheet_add_aoa(fulfillment.book.Sheets.徐英,[['创建人','采购日期'],['履约填表人','2026/03/04']],{origin:'J1'});
 for(const purchase of [
  makeBook([...ph,'创建时间','创建人'],[[...po(),'2026/04/01','采购甲']]),
  ...['','2026/2/30','2026年3月',0].map(date=>makeBook([...ph,'创建时间','创建人','采购日期'],[[...po(),'2026/04/01','采购甲',date]]))
 ]){
  const r=C.build({purchase,fulfillment});
  assert.equal(r.canExport,true);
  assert.deepEqual(r.summary[0].slice(2,4),['采购甲','']);
  assert.deepEqual(r.detail[0].slice(3,5),['采购甲','']);
  assert.deepEqual(r.orderDetail[0].slice(3,5),['采购甲','']);
 }
 const missing=build([], [fu()]);
 assert.deepEqual(missing.summary[0].slice(2,4),['','']);
 assert.deepEqual(missing.detail[0].slice(3,5),['','']);
});

test('同单合并订单信息只读取一次，跨单空白保留对应位置，兼容1904日期及公式缓存',()=>{
 const purchase=makeBook([...ph,'创建人','采购日期'],[
  [...po('CGDD1',1),'甲人',''],[...po('CGDD1',2),'',''],[...po('CGDD2',3),'',43830.5]
 ]);
 purchase.book.Workbook={WBProps:{date1904:true}};
 const sheet=purchase.book.Sheets.Sheet1;
 sheet['!merges']=[X.utils.decode_range('L2:L3')];
 sheet.M4.f='43830+0.5';
 const r=C.build({purchase,fulfillment:source([fu('CGDD1+CGDD2',8)],'f')});
 assert.deepEqual(r.orderDetail.filter(row=>row[5]==='CGDD1').map(row=>row[3]),['甲人','甲人']);
 const first=r.summary[0][C.SUMMARY.indexOf('金蝶订单号')].startsWith('CGDD1');
 assert.deepEqual(r.summary[0].slice(2,4),first?['甲人\n','\n2024-01-01']:['\n甲人','2024-01-01\n']);
});

test('CGDD016548：原单有同物料但 OA 不符，按唯一的同 OA 等量余额核实履约单号，不误关单',()=>{
 const old='CGDD014216',actual='CGDD016548',code='1015010132';
 const a='MDST-WCBH20260515003',b='MDST-GYLTB20261117258';
 const supply=(id,qty,oa,state='未关闭')=>po(id,qty,'嘉兴迈锐医疗器械有限公司',code,state,'正常','全球招商事业部','汪雨琪',qty,0,oa);
 const demand=(id,qty,oa)=>fu(id,qty,'迈锐',code,'全球招商事业部','全球招商事业部','汪雨琪',0,oa);
 const p=[supply(old,30,b),supply(actual,26,a),supply('CGDD013038',26,a,'已关闭')];
 const f=[demand(old,26,a),demand(old,4,b),demand(actual,0,a)];
 for(const rows of [f,[...f].reverse()]){
  const out=build(p,rows);
  for(const [sheet,col] of [['detail',DIFF.金蝶订单号],['orderDetail',ORDER.单据编号]]){
   const hits=out[sheet].filter(row=>row[col]===actual);
   assert.equal(hits.length,1);
   assert.equal(hits[0][0],'单号有误');
   assert.equal(hits[0].at(-3),'');
   assert.match(hits[0].at(-2),/核实履约表采购订单号是否要从CGDD014216改为CGDD016548/);
   assert.match(hits[0].at(-2),/1015010132.*26件/);
  }
  assert.equal(out.summary.length,1);
  assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[56,30,-26]);
  assert.match(out.summary[0].at(-2),/从CGDD014216改为CGDD016548/);
  assert.match(out.summary[0].at(-3),/CGDD014216.*30.*4/s);
  const live=out.detail.find(r=>r[DIFF.金蝶订单号]===actual);
  assert.deepEqual(live.slice(DIFF.金蝶剩余入库数量,DIFF.差额+1),[26,26,0]);
  assert.deepEqual(out.detail.find(r=>r[DIFF.金蝶订单号]===old).slice(DIFF.金蝶剩余入库数量,DIFF.差额+1),[30,4,-26]);
  assert.doesNotMatch(actions(out),/整单关闭|终止|重叠|OA校准/);
  assert.equal(out.fulfillmentRows.find(row=>row.qty===26).rawOrder,old);
  assert.equal(out.stats.coveredOpenPurchaseRows,2);
 }
 const fixed=build(p,[demand(actual,26,a),...f.slice(1)]);
 assert.equal(fixed.orderDetail.find(row=>row[ORDER.单据编号]===actual)[0],'一致');
 assert.deepEqual(fixed.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[56,30,-26]);
 assert.equal(fixed.detail.length,1);
});

test('同 OA 等量换号按单汇总，原单余量未确认时不建议终止，未交付零行不占用',()=>{
 const p=[purchaseLine(9,oaB),...([3,5].map(q=>po('CGDD2',q,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',q,0,oaA)))];
 const out=build(p,[fulfillmentLine(3),fulfillmentLine(5),fulfillmentLine(0,oaA,'CGDD2')]);
 assert.equal(out.summary.length,1);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[17,8,-9]);
 const r=out.detail.find(row=>row[DIFF.金蝶订单号]==='CGDD2');
 assert.deepEqual(r.slice(DIFF.金蝶剩余入库数量,DIFF.差额+1),[8,8,0]);
 assert.match(r.at(-2),/从CGDD1改为CGDD2/);
 assert.doesNotMatch(actions(out),/行终止|整单关闭|变更单/);
 assert.equal(out.orderDetail.reduce((n,row)=>n+row[ORDER.有效未交付数量],0),17);
});

test('不挪用已认领、异常、跨供应商或不同事业部的数量，多个候选或多笔争用时不指定换单',()=>{
 const old=purchaseLine(9,oaB),need=fulfillmentLine(8);
 const alt=po('CGDD2',8,'甲有限公司','001','未关闭','正常','国内事业部','运营甲',8,0,oaA);
 const changed=(r,i,v)=>r.map((x,j)=>j===i?v:x);
 const noMove=result=>assert.ok(result.records.every(r=>!r.fulfillmentAction.includes('是否要从')));
 for(const [idx,value] of [[4,'乙有限公司'],[2,'海外事业二部'],[1,oaA+'9'],[5,'002'],[8,7],[8,''],[8,'异常'],[9,'已关闭']]){
  noMove(build([old,changed(alt,idx,value)],[need]));
 }
 for(const qty of [8,null,-1])noMove(build([old,alt],[need,fulfillmentLine(qty,oaA,'CGDD2')]));
 for(const qty of [0,null,-1])noMove(build([old,alt],[fulfillmentLine(qty)]));
 noMove(build([purchaseLine(9,oaA),alt],[need]));
 const terminated=makeBook([...ph,'业务终止'],[[...old,'正常'],[...alt,'业务终止']]);
 noMove(build([],[need],{purchase:terminated}));
 for(const out of [
  build([old,alt,changed(alt,0,'CGDD3')],[need]),
  build([old,alt,changed(old,0,'CGDD3')],[need,fulfillmentLine(8,oaA,'CGDD3')])
 ]){
  noMove(out);
  assert.doesNotMatch(actions(out),/整单关闭|行终止/);
 }
});

test('同单美洲部有100件，两渠道分别需60和40件，不能跨渠道抵扣',()=>{
 const order=channelPo('001',100,0,americas);
 const needs=[channelFu('001',60,americas),channelFu('001',40,multi)];
 for(const rows of [needs,[...needs].reverse()]){
  const out=buildSameSubject([order],rows);
  const us=out.summaryRecords.find(r=>r.channel===americas);
  const other=out.summaryRecords.find(r=>r.channel===multi);
  assert.deepEqual([us.pqty,us.fqty,us.difference],[100,60,-40]);
  assert.deepEqual([other.pqty,other.fqty,other.difference],[null,40,40]);
  assert.match(us.action,/变更单第1行.*关联数量≤60.*100改为60/);
  assert.match(other.action,/新建采购订单数量40件.*主体甲/);
  assert.doesNotMatch(us.action+other.action,/100改为40|新建采购订单数量60件/);
 }
});

test('双号写订单调整并存在未认领余量时，只按履约来源查明单号，不重复下单',()=>{
 const out=buildSameSubject([purchaseLine(60)],[fulfillmentLine(60,'订单调整','订单调整')]);
 assert.equal(out.canExport,true);
 assert.deepEqual(out.summary[0].slice(SUM.金蝶剩余入库数量,SUM.差额+1),[60,60,0]);
 assert.match(out.summary[0].at(-2),/徐英第2行.*60件.*采购主体.*CGDD1.*重新核对/);
 assert.ok(out.subjectHints.some(g=>g.rows.some(r=>r.row===2)));
 assert.equal(actions(out).trim(),'');
});
