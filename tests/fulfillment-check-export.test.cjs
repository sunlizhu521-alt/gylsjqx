const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),Z=require('../vendor/jszip.min.js'),E=require('../fulfillment-check-export.js'),C=require('../fulfillment-check-core.js');
function book(name){const b=X.utils.book_new(),s=X.utils.aoa_to_sheet([['编号','数量'],['001',0.5],['002',0],['003',2]]);s.B4={t:'n',f:'B2+B3+1.5',v:2};s.A2.c=[{a:'人工',t:'原批注'}];s['!merges']=[{s:{r:4,c:0},e:{r:4,c:1}}];s['!ref']='A1:B5';s['!cols']=[{wch:24},{wch:16,hidden:true}];s['!rows']=[{hpt:30},{hpt:26,hidden:true}];s['!autofilter']={ref:'A1:B4'};X.utils.book_append_sheet(b,s,name);return b;}
const bytes=b=>X.write(b,{type:'buffer',bookType:'xlsx',bookSST:true});
const result={
 canExport:true,
 summary:[['数量差异','徐英','采购甲','2026-12-28','国内事业部','国内事业部','运营甲','MDST-OA1','CGDD1','甲','护理线','系列A','001','SKU1','名称1',0.3,0.5,0.2,'1. CGDD1-001-剩余入库0.3 → 原采购订单变更（原采购订单数量由10调整到10.2）','','订单履约表｜徐英｜第2行\n采购订单表｜采购｜第2行']],
 detail:[['数量差异','按采购订单号','徐英','采购甲','2026-12-28','国内事业部','国内事业部','运营甲','MDST-OA1','MDST-OA1','CGDD1','甲','甲','护理线','系列A','001','SKU1','名称1','CGDD1（未关闭+正常）',0.3,0.5,0.2,'采购订单表｜采购｜第2行','订单履约表｜徐英｜第2行','按采购订单号','1. CGDD1-001-剩余入库0.3 → 原采购订单变更（原采购订单数量由10调整到10.2）','','订单履约表｜徐英｜第2行\n采购订单表｜采购｜第2行']],
 orderDetail:[['数量差异','按采购订单号','徐英','采购甲','2026-12-28','CGDD1','在途未完（剩0.3）','MDST-OA1','MDST-OA1','未关闭','正常','正常','未关闭+正常','国内事业部','国内事业部','运营甲','甲','护理线','系列A','001','SKU1','名称1',10,9.7,0.3,0.3,0.5,0.2,'CGDD1-001-剩余入库0.3-添加0.2（调整到0.5）','','订单履约表｜徐英｜第2行\n采购订单表｜采购｜第2行']]
};
const section=(xml,n)=>(xml.match(new RegExp('<'+n+'\\b[^>]*>([\\s\\S]*?)</'+n+'>'))||[])[1]||'';

test('三张结果表先于全部原表；原母包非元数据部分逐字保留；数值格式为整数 0 且居中细边框',async()=>{
 const a=book('采购'),b=book('徐英');X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([['原表其他'],[123]]),'隐藏表');b.Workbook={Sheets:[{Hidden:0},{Hidden:2}]};
 const p=bytes(a),f=bytes(b),out=await E(p,f,result),z=await Z.loadAsync(out),source=await Z.loadAsync(f),read=X.read(out,{type:'array',cellStyles:true,cellNF:true});
 assert.deepEqual(read.SheetNames,['汇总','差异明细','金蝶订单明细','采购','徐英','隐藏表']);
 assert.equal(read.Workbook.Sheets[5].Hidden,2);
 const changed=new Set(['xl/workbook.xml','xl/_rels/workbook.xml.rels','xl/styles.xml','[Content_Types].xml','docProps/app.xml']);
 for(const n of Object.keys(source.files).filter(n=>!source.files[n].dir&&!changed.has(n)))assert.equal(await z.file(n).async('base64'),await source.file(n).async('base64'),n);
 for(const name of ['采购','徐英']){assert.equal(read.Sheets[name].B4.f,'B2+B3+1.5');assert.equal(read.Sheets[name].B4.v,2);assert.match(read.Sheets[name].A2.c[0].t,/原批注/);assert.equal(read.Sheets[name]['!autofilter'].ref,'A1:B4');assert.deepEqual(read.Sheets[name]['!merges'],a.Sheets.采购['!merges']);}
 assert.deepEqual(X.utils.sheet_to_json(read.Sheets.汇总,{header:1})[0],C.SUMMARY);
 assert.deepEqual(X.utils.sheet_to_json(read.Sheets.差异明细,{header:1})[0],C.DETAIL);
 assert.deepEqual(X.utils.sheet_to_json(read.Sheets.金蝶订单明细,{header:1})[0],C.ORDER_DETAIL);
 for(const removed of ['金蝶四态分布','采购单号状态校准','OA号校准','履约采购订单号','金蝶采购数量','金蝶累计入库数量','金蝶目标剩余入库']){
  assert(!C.SUMMARY.includes(removed));assert(!C.DETAIL.includes(removed));assert(!C.ORDER_DETAIL.includes(removed));
 }
 assert(C.SUMMARY.includes('建议履约表动作'));assert(C.DETAIL.includes('建议履约表动作'));assert(C.ORDER_DETAIL.includes('建议履约表动作'));
 assert(C.SUMMARY.includes('来源位置'));assert(C.DETAIL.includes('来源位置'));assert(C.ORDER_DETAIL.includes('来源位置'));
 assert.equal(C.SUMMARY.indexOf('运营'),C.SUMMARY.indexOf('销售分渠道')+1);
 assert.equal(C.DETAIL.indexOf('运营'),C.DETAIL.indexOf('销售分渠道')+1);
 for(const [name,start] of [['汇总',1],['差异明细',2],['金蝶订单明细',2]]){
  const [head,row]=X.utils.sheet_to_json(read.Sheets[name],{header:1});
  assert.equal(read.Sheets[name][start===1?'D2':'E2'].t,'s');
  assert.deepEqual(head.slice(start,start+3),['跟单员','金蝶创建人','采购日期']);
  assert.deepEqual(row.slice(start,start+3),['徐英','采购甲','2026-12-28']);
 }
 assert.equal(read.Sheets.汇总.P2.t,'n');assert.equal(read.Sheets.汇总.P2.v,0.3);assert.equal(read.Sheets.汇总.P2.z,'0');
 assert.equal(read.Sheets.差异明细.P2.t,'s');assert.equal(read.Sheets.差异明细.P2.v,'001');
 assert.equal(read.Sheets.汇总.A1.s.fgColor.rgb,'315B9D');
 assert.equal(read.Sheets.汇总['!autofilter'].ref,'A1:U2');
 assert.equal(read.Sheets.差异明细['!autofilter'].ref,'A1:AB2');
 assert.equal(read.Sheets.金蝶订单明细['!autofilter'].ref,'A1:AE2');
 const styles=await z.file('xl/styles.xml').async('string'),original=await source.file('xl/styles.xml').async('string');
 for(const name of ['fonts','fills','borders','cellXfs'])assert(section(styles,name).startsWith(section(original,name)),name);
 const types=await z.file('[Content_Types].xml').async('string'),parts=[...types.matchAll(/PartName="([^"]+)"/g)].map(m=>m[1]);
 assert.equal(new Set(parts).size,parts.length,'no duplicate content types');
 const xml=await z.file('xl/fulfillment-check-import/result0.xml').async('string');
 assert.match(xml,/state="frozen"/);assert.doesNotMatch(xml,/tableParts/);assert.match(styles,/style="thin"/);
});

test('长单逐条换行后只缩小汇总建议的字号，保留单格、换行和完整内容',async()=>{
 const plan=['1. 【CGDD013707】整单方案：15条行终止，另21条下推金蝶变更单（36条明细）',
  ...Array.from({length:15},(_,i)=>`   · 采购订单内第${i+1}行｜行终止（剩余1→0）`),
  ...Array.from({length:21},(_,i)=>`   · 变更单第${i+1}行｜35→30`)].join('\n');
 const orders=['1. 【OA备货流程号：MDST-TEST20260101001】向甲新建采购订单',...Array.from({length:25},(_,i)=>`   · 100701000${i}｜5件｜海外事业一部*多渠道部｜CGDD010842 无此物料，无需终止｜履约表：李奇第${i+2}行未交付5件（事业部：海外事业一部｜销售分渠道：海外事业一部*多渠道部｜运营：运营甲）`)].join('\n');
 const summary=[result.summary[0].with(C.SUMMARY.indexOf('建议金蝶更新动作'),plan),result.summary[0],result.summary[0].with(C.SUMMARY.indexOf('建议金蝶更新动作'),orders)];
 const out=await E(bytes(book('采购')),bytes(book('徐英')),{...result,summary});
 const sheet=X.read(out,{type:'array',cellStyles:true}).Sheets.汇总;
 assert.equal(sheet.S2.v,plan);
 assert.equal(sheet.S4.v,orders);
 assert.ok(sheet['!cols'][18].width>140);
 assert.equal(sheet['!autofilter'].ref,'A1:U4');
 const zip=await Z.loadAsync(out),styles=await zip.file('xl/styles.xml').async('string');
 const xml=await zip.file('xl/fulfillment-check-import/result0.xml').async('string');
 const xfs=section(styles,'cellXfs').match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
 const fonts=section(styles,'fonts').match(/<font>[\s\S]*?<\/font>/g);
 const style=addr=>xfs[xml.match(new RegExp(`<c r="${addr}" s="(\\d+)"`))[1]];
 const font=addr=>fonts[style(addr).match(/fontId="(\d+)"/)[1]];
 assert.match(xml,/<row r="2" ht="409"/);
 assert.match(style('S2'),/wrapText="1"/);
 assert.match(font('S2'),/<sz val="7"/);
 assert.match(font('S4'),/<sz val="10"/);
 for(const addr of ['T2','S3'])assert.match(font(addr),/<sz val="11"/);
});

test('汇总无需金蝶更新时保留空单元格样式和履约动作',async()=>{
 const keep='1. 删除采购订单号：CGDD010849\n2. 保留采购订单号：CGDD010875';
 const summary=[result.summary[0].with(C.SUMMARY.indexOf('建议金蝶更新动作'),'').with(C.SUMMARY.indexOf('建议履约表动作'),keep)];
 const bytesOut=await E(bytes(book('采购')),bytes(book('徐英')),{...result,summary});
 const sheet=X.read(bytesOut,{type:'array',sheetStubs:true}).Sheets.汇总;
 assert.equal(sheet.S2?.v,undefined);
 assert.equal(sheet.T2.v,keep);
 const zip=await Z.loadAsync(bytesOut);
 assert.match(await zip.file('xl/fulfillment-check-import/result0.xml').async('string'),/<c r="S2" s="\d+"\/>/);
});

test('名称冲突不覆盖源表；无公式与名称的采购表可安全改名',async()=>{
 const p=book('同名'),b=book('同名');delete p.Sheets.同名.B4.f;delete p.Sheets.同名['!autofilter'];
 const out=await E(bytes(p),bytes(b),result);
 assert.deepEqual(X.read(out,{type:'array'}).SheetNames,['汇总','差异明细','金蝶订单明细','采购-同名-1','同名']);
 await assert.rejects(E(bytes(b),bytes(b),result),/重名且含公式/);
 await assert.rejects(E(bytes(p),bytes(book('汇总')),result),/已有/);
 await assert.rejects(E(bytes(p),bytes(book('金蝶订单明细')),result),/已有/);
});

test('原始空白和数值零不混淆；特殊采购结构明确停止，不静默丢失',async()=>{
 const p=book('采购'),b=book('徐英');
 const r={...result,detail:[result.detail[0].map((v,i)=>[19,21].includes(i)?null:v)]};
 const out=X.read(await E(bytes(p),bytes(b),r),{type:'array'});
 assert.equal(out.Sheets.差异明细.T2?.v,undefined);assert.equal(out.Sheets.差异明细.U2.v,0.5);
 const z=await Z.loadAsync(bytes(p));
 z.file('xl/worksheets/sheet1.xml',(await z.file('xl/worksheets/sheet1.xml').async('string')).replace('</worksheet>','<tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>'));
 await assert.rejects(E(await z.generateAsync({type:'uint8array'}),bytes(b),result),/结构化表/);
});

test('结果表普通数值使用整数格式 0 且完整保留原精度；原表格式与公式保持不变',async()=>{
 const values=[1378,0,-60,0.25,-0.125,1234.56789],p=book('采购'),b=book('徐英');
 b.Sheets.徐英.B4.z='0.###############';
 const r={
  ...result,
  summary:values.map(v=>result.summary[0].map((old,i)=>[15,16,17].includes(i)?v:old)),
  detail:values.map(v=>result.detail[0].map((old,i)=>[19,20,21].includes(i)?v:old)),
  orderDetail:values.map(v=>result.orderDetail[0].map((old,i)=>[23,24,25].includes(i)?v:old))
 };
 const out=X.read(await E(bytes(p),bytes(b),r),{type:'array',cellNF:true});
 for(const [name,columns] of [['汇总',['P','Q','R']],['差异明细',['T','U','V']],['金蝶订单明细',['X','Y','Z']]]){
  for(const [i,value] of values.entries())for(const column of columns){
   const cell=out.Sheets[name][column+(i+2)];
   assert.equal(cell.v,value);assert.equal(cell.t,'n');assert.equal(cell.z,'0');assert.equal(cell.w,X.SSF.format('0',value));
  }
 }
 assert.equal(out.Sheets.徐英.B4.z,'0.###############');assert.equal(out.Sheets.徐英.B4.v,2);assert.equal(out.Sheets.徐英.B4.f,'B2+B3+1.5');
});
