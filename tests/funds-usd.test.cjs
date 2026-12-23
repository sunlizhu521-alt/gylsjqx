const test=require('node:test'),assert=require('node:assert/strict');
const X=require('../vendor/xlsx.full.min.js'),C=require('../funds-core.js');
const {fixture,append,ID}=require('./funds-progress-fixtures.cjs');
const usd=(v,z='\\$#,##0.00;[Red]\\$\\-#,##0.00')=>({t:'n',v,z});
const display=c=>X.SSF.format(c.z,c.v);
const normal=(result,name='合成供应商2')=>result.normalRows.filter(row=>row[1].v===name).map(row=>Object.fromEntries(result.normalHeaders.map((h,i)=>[h,row[i]])));
const ledger=i=>i.ledger.book.Sheets['对账明细-徐英'];
test('台账数值、公式和文本美元保留金额及美元符号，零余额公式也显示美元',()=>{
 for(const source of [usd(107748.07),usd(107748.07,'[$$-409]#,##0.00'),{...usd(107748.07,'"$"0.00'),f:'100000+7748.07'},{t:'s',v:'$107,748.07'},{t:'n',v:107748.07,w:'$107,748.07'}]){
  const i=fixture(),s=ledger(i);s.H2=source;s.M2=usd(107748.07);s.N2.v='是';delete s.D2;delete s.I2;
  const before=JSON.stringify(i),result=C.build(i),[row]=normal(result);
  assert.equal(JSON.stringify(i),before);
  for(const key of ['本次申请付款金额','已付金额']){assert.equal(row[key].t,'n');assert.equal(row[key].v,107748.07);assert.equal(display(row[key]),'$107748.07');}
  assert.equal(display(row.剩余金额),'$0.00');assert.match(row.剩余金额.f,/^E\d+-O\d+$/);
  const issue=result.issues.find(x=>x.kind==='payment-date');
  assert.match(issue.targetLabel,/\$107748\.07/);assert.match(issue.historyKey,/USD/);
  assert.equal(display(row.开票金额),'200.00');
 }
});
test('空已付不补零，原剩余金额保留美元，区域代码和人民币格式不误判',()=>{
 const i=fixture(),s=ledger(i);s.H2=usd(107748.07);delete s.M2;s.O2={...usd(107748.07),f:'H2-M2'};
 const [row]=normal(C.build(i));assert.equal(row.已付金额.v,'');assert.equal(display(row.剩余金额),'$107748.07');
 for(const fmt of ['[$-409]0.00','[$¥-804]#,##0.00','"￥"0.00','0.00']){s.H2=usd(200,fmt);s.O2={t:'n',v:200};assert.equal(display(normal(C.build(i))[0].本次申请付款金额),'200.00');}
 assert.equal(C.money({v:'($1,234.50)'}).cents,-123450n);
 for(const v of ['$', '$1.234','12$34','$￥50','USD待定'])assert(C.money({v}).invalid);
});
test('同供应商同额的美元和人民币分开匹配，申请汇总缺少格式时按唯一流程核实币种',()=>{
 const i=fixture(),s=ledger(i);s.H2=usd(200);s.M2.v=25;
 append(i,'ledger',[46300,'合成供应商2','迈德斯特',ID(5),46300,200,'人民币',200,46335,'','',200,0,'否',200,'否','否'],'对账明细-徐英');
 const oa=i.oa.book.Sheets.Sheet0;
 X.utils.sheet_add_aoa(oa,[['币种'],['人民币'],['美元']],{origin:'I1'});
 append(i,'oa',[ID(5),'合成供应商2',200,'审核','','归档','','','人民币']);
 const r=C.build(i),[dollar,yuan]=normal(r);
 assert.equal(dollar.合同编号.v,ID(2));assert.equal(yuan.合同编号.v,ID(5));assert.equal(display(dollar.剩余金额),'$175.00');
 assert.equal(dollar.是否提交付款申请单.v,'已提交');assert.equal(yuan.是否提交付款申请单.v,'未申请');
 assert.equal(display(r.progressRows[1][6]),'$200.00');
 i.applications.book.Sheets.付款申请汇总.E3={t:'s',v:'￥200.00'};
 const conflict=C.build(i);assert.equal(normal(conflict)[0].是否提交付款申请单.v,'未申请');assert.equal(conflict.progressRows[1].at(-1).v,'待核对');
});
test('美元谈判明细、总额校验和生成的核对表保留币种，不与人民币分期抵销',()=>{
 const i=fixture(),s=i.negotiated.book.Sheets.十一月谈判付款主表;s.D2=usd(100);s.J2.v='11月2日-$40\n11月9日-$60';
 const l=i.ledger.book.Sheets['对账明细-李奇'];l.H2=usd(90);l.M2=usd(30);
 append(i,'ledger',[46300,'合成供应商1','迈德斯特',ID(9),46300,10,'人民币',10,46335,'','',10,0,'否',10,'是','是'],'对账明细-李奇');
 const r=C.build(i);assert.deepEqual(r.negotiatedSummaryRows.map(row=>display(row[6])),['$40.00','$60.00']);
 assert.equal(display(r.totalValidation.rows[0][5]),'$100.00');
 const audit=r.reviewRows.find(row=>row[5].v.startsWith('台账金额差异核对'));assert.equal(display(audit[3]),'$100.00');assert.match(audit[5].v,/差额（谈判减台账）\$10\.00/);
});
test('人民币实付不能冲抵美元申请，币种冲突时保留原值并提示',()=>{
 const i=fixture(),s=ledger(i);s.H2=usd(200);s.M2={t:'s',v:'￥50.00'};s.O2=usd(180);
 const result=C.build(i),[r]=normal(result);
 assert(result.issues.some(x=>x.kind==='amount'&&x.message.includes('币种不一致')));
 assert.equal(display(r.剩余金额),'$180.00');assert.equal(r.剩余金额.f,undefined);
 assert.equal(display(r.已付金额),'50.00');
});
test('美元分批申请只使用同币种的出纳支付依据',()=>{
 const i=fixture(),s=ledger(i),o=i.oa.book.Sheets.Sheet0;s.H2=usd(200);
 o.C3=usd(200);i.applications.book.Sheets.付款申请汇总.E3=usd(40);
 const state=note=>{
  o.H3.v='[出纳执行]\n部分支付：'+note+'\n合成出纳 2026-11-01 15:30:00';
  return C.build(i).progressRows[1].at(-1).v;
 };
 assert.equal(state('$40.00'),'已付款');assert.equal(state('人民币40元'),'待核对');
});
test('同日明细混有人民币时不把它加到美元合计',()=>{
 const i=fixture(),s=i.negotiated.book.Sheets.十一月谈判付款主表;
 s.D2=usd(100);s.J2.v='11月2日-$40\n11月2日-￥60';
 const result=C.build(i);assert.equal(result.totalValidation.rows[0][17].v,'待核对');
 assert.match(result.totalValidation.rows[0][18].v,/币种/);
 assert(result.issues.some(x=>x.kind==='summary-date'&&x.message.includes('币种')));
 assert(!result.negotiatedSummaryRows.some(row=>row[6].v===100));
});
