const test=require('node:test'),assert=require('node:assert/strict'),X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-core.js');
function fixture(){const w=X.utils.book_new();for(const name of C.SHEETS){const h=[...C.COLUMNS.slice(0,23)].reverse().concat('下单日期');const r=h.map(k=>k==='下单日期'?'':k==='下单月份'?'2026-10':k==='采购下单人'?'原表采购员':k==='物料编码'?'00123':k==='SKU'?'SKU-001':k==='合同约定交期'?'2026年8月14日':k==='生产中交付时间'?'/':k==='未生产预计交付时间'?'':k==='未交付数量'?0:'样例');X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['标题'],h,r,r]),name);}return w;}
test('四表按姓名顺序匹配不同列位，保留重复、零和文本编码',()=>{const r=C.merge(fixture());assert.equal(r.rows.length,8);assert.deepEqual(r.counts.map(x=>x.sheet),C.SHEETS);assert.equal(r.rows[0][0].v,'原表采购员');assert.equal(C.COLUMNS[1],'事业部');assert.equal(r.rows[0][7].v,'00123');assert.equal(r.rows[0][10].v,0);assert.equal(r.rows[0][16].t,'n');assert.equal(r.rows[0][17].v,'/');assert.equal(r.rows[0][18].v,'');const w=X.read(X.write(C.workbook(r),{type:'buffer',bookType:'xlsx'}),{cellNF:true});assert.equal(w.Sheets.汇总表.T2.t,'s');assert.equal(w.Sheets.汇总表.T2.z,'@');assert.equal(w.Sheets.汇总表.T2.v,'2026年8月14日');assert.equal(w.Sheets.汇总表['!autofilter'].ref,'A1:W9');});
test('日期真实类型、1904体系、闰日、无效日期与空白',()=>{const c=C.dateCell({v:'2026-08-14 23:59:59'},false);assert.equal(X.SSF.format(c.z,c.v),'2026年8月14日');assert.equal(C.dateCell({v:c.v-1462},true).v,c.v);assert.ok(C.dateCell({v:'2026-02-29'}).invalid);assert.equal(C.dateCell({v:'2024-02-29'}).t,'n');assert.equal(C.dateCell({v:''}).v,'');assert.ok(C.dateCell({v:'10月中旬'}).invalid);});
test('历史订单按2025年1月保存真实日期，忽略空格且不猜测其他说明',()=>{
 for(const value of ['历史订单',' 历史\n订单 '])for(const date1904 of [false,true]){const cell=C.dateCell({v:value},date1904,2030);assert.equal(cell.t,'n');assert.equal(cell.v,45658);assert.equal(X.SSF.format(cell.z,cell.v),'2025年1月');}
 assert.ok(C.dateCell({v:'历史订单待确认'}).invalid);assert.equal(C.dateCell({v:''}).v,'');assert.equal(C.dateCell({v:'/'}).v,'/');
 const source=fixture();source.Sheets.徐英.X3={t:'s',v:'历史订单'};source.Sheets.徐英.C3={t:'s',v:'历史订单'};const result=C.merge(source),sheet=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true}).Sheets.汇总表;
 assert.equal(sheet.E2.t,'s');assert.equal(sheet.E2.z,'@');assert.equal(sheet.E2.v,'2025年1月');assert.equal(result.rows[0][C.COLUMNS.indexOf('下单月份')].v,45658);assert.ok(!result.warnings.some(w=>w.includes('历史订单')));assert.equal(source.Sheets.徐英.X3.v,'历史订单');
});
test('旧缓存仅迁移日期字段的历史订单，不改数量与其他文字',()=>{
 const original=snapshot([['MAT',123]]);original.sources=[{sheet:'徐英',row:2}];for(const key of ['下单日期','下单月份','合同约定交期','生产中交付时间','未生产预计交付时间','物料名称'])original.rows[0][C.COLUMNS.indexOf(key)]={t:'s',v:'历史订单'};
 original.warnings=['徐英!D2：日期“历史订单”无法识别，保留原文','徐英!E2：日期“待确认”无法识别，保留原文'];const migrated=C.currentScope(original);
 assert.equal(migrated.rows[0][C.COLUMNS.indexOf('下单日期')].v,45658);assert.equal(migrated.rows[0][C.COLUMNS.indexOf('下单月份')].v,45658);assert.equal(migrated.rows[0][C.COLUMNS.indexOf('未交付数量')].v,123);assert.equal(migrated.rows[0][C.COLUMNS.indexOf('物料名称')].v,'历史订单');assert.deepEqual(migrated.warnings,[original.warnings[1]]);assert.equal(original.rows[0][C.COLUMNS.indexOf('下单日期')].v,'历史订单');
});
test('下单月份斜杠默认2026年4月，仅处理指定字段并保留源值',()=>{
 for(const date1904 of [false,true]){const source=fixture();source.Workbook={WBProps:{date1904}};source.Sheets.徐英.C3={t:'s',v:' / '};source.Sheets.徐英.C4={t:'s',v:''};source.Sheets.徐英.X3={t:'s',v:'/'};
 const result=C.merge(source),cell=result.rows[0][C.COLUMNS.indexOf('下单月份')];assert.equal(cell.t,'n');assert.equal(cell.v,46113);assert.equal(X.SSF.format(cell.z,cell.v),'2026年4月');assert.equal(result.rows[1][20].v,'');assert.equal(result.rows[0][23].v,'/');assert.equal(result.rows[0][17].v,'/');assert.equal(source.Sheets.徐英.C3.v,' / ');
 const cached=structuredClone(result);cached.rows[0][20]={t:'s',v:' / '};assert.deepEqual(C.currentScope(cached).rows[0][20],cell);assert.equal(cached.rows[0][20].v,' / ');}
});
test('年月文本保存真实日期并显示中文月份，无效月份保留原文',()=>{
 for(const value of ['2025-11','2025-1','2025年11月',' 2025 / 11 ']){const cell=C.dateCell({v:value});assert.equal(cell.t,'n');assert.equal(X.SSF.format(cell.z,cell.v),value==='2025-1'?'2025年1月':'2025年11月');}
 for(const value of ['2025-0','2025-13','2025-11待定'])assert.ok(C.dateCell({v:value}).invalid);
 const source=fixture();source.Sheets.徐英.C3={t:'s',v:'2025-11'};source.Sheets.徐英.X3={t:'s',v:'2025-11'};source.Sheets.徐英.N3={t:'s',v:'2025-11'};const result=C.merge(source);assert.equal(X.SSF.format(result.rows[0][20].z,result.rows[0][20].v),'2025年11月');assert.equal(source.Sheets.徐英.C3.v,'2025-11');assert.equal(result.rows[0][9].v,'2025-11');
 const saved=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true});assert.equal(saved.Sheets.汇总表.E2.t,'s');assert.equal(saved.Sheets.汇总表.E2.z,'@');assert.equal(saved.Sheets.汇总表.E2.v,'2025年11月');
 const cached=structuredClone(result);cached.rows[0][20]={t:'s',v:'2025-11'};cached.rows[0][23]={t:'s',v:'2025-11'};cached.warnings=['徐英!X3：日期“2025-11”无法识别，保留原文','徐英!X4：日期“2025-13”无法识别，保留原文'];const migrated=C.currentScope(cached);assert.equal(migrated.rows[0][20].t,'n');assert.equal(migrated.rows[0][23].t,'n');assert.deepEqual(migrated.warnings,[cached.warnings[1]]);
});
test('OA备货单号缺失或斜杠填无，已有编号和其他单号不变，预览导出缓存一致',()=>{
 for(const value of [undefined,'',' \n ','/',' / ','OA001','0','无']){const source=fixture();source.Sheets.徐英.B3={t:'s',v:value};source.Sheets.徐英.A3={t:'s',v:''};const result=C.merge(source),expected=['OA001','0','无'].includes(value)?value:'无';assert.equal(result.rows[0][21].v,expected);assert.equal(result.rows[0][22].v,'');assert.equal(source.Sheets.徐英.B3.v,value);
 const saved=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}));assert.equal(saved.Sheets.汇总表.G2.v,expected);
 result.rows[0][21]={t:'s',v:value};assert.equal(C.currentScope(result).rows[0][21].v,expected);assert.equal(C.summaryRows(result.rows,result.sources)[0][6].v,expected);}
 const source=fixture();delete source.Sheets.徐英.B2;const result=C.merge(source);assert.equal(result.rows[0][21].v,'无');assert.ok(result.warnings.includes('徐英：缺少列“OA备货单号”，已填“无”'));
 const old=snapshot([['MAT',123]]);old.rows[0]=old.rows[0].slice(0,20);assert.equal(C.currentScope(old).rows[0][21].v,'无');assert.equal(C.summaryRows(old.rows)[0][6].v,'无');assert.equal(old.rows[0].length,20);
});
test('缺表、缺列、重复列明确阻止导出；日期异常保留且溯源',()=>{let w=fixture();delete w.Sheets.徐英;assert.throws(()=>C.merge(w),/缺少工作表/);w=fixture();w.Sheets.徐英.D2.v='缺失';assert.throws(()=>C.merge(w),/缺少列/);w=fixture();w.Sheets.徐英.Y2={t:'s',v:'SKU'};w.Sheets.徐英['!ref']='A1:Y4';assert.throws(()=>C.merge(w),/重复列/);w=fixture();w.Sheets.徐英.G3={t:'s',v:'待定'};let r=C.merge(w);assert.equal(r.warnings.length,1);assert.match(r.warnings[0],/徐英!G3/);});
test('导出名称使用上传名称和日期，更新版替换为汇总版',()=>{
 assert.equal(C.exportFilename('订单履约明细跟进表截止2026.10.8-10.10更新版.xlsx'),'订单履约明细跟进表截止2026.10.8-10.10汇总版.xlsx');
 assert.equal(C.exportFilename('订单2026.11.1更新版.XLS'),'订单2026.11.1汇总版.xlsx');
 assert.equal(C.exportFilename('订单2026.10.8.xlsx'),'订单2026.10.8汇总版.xlsx');
 assert.equal(C.exportFilename('订单汇总版.xlsx'),'订单汇总版.xlsx');
 for(const input of ['订单汇总版_V5.xlsx','订单汇总版-v12.XLSX','订单更新版_V0.xls',' 订单更新版_V2.xlsx '])assert.equal(C.exportFilename(input),'订单汇总版.xlsx');
 assert.equal(C.exportFilename('订单_V3.xlsx'),'订单汇总版.xlsx');
 assert.equal(C.exportFilename('订单V3.xlsx'),'订单V3汇总版.xlsx');
 assert.equal(C.exportFilename('订单_V3备注.xlsx'),'订单_V3备注汇总版.xlsx');
 assert.equal(C.exportFilename(''),'订单履约表汇总版.xlsx');
});
function snapshot(items){return {rows:items.map(([code,qty,owner='采购员',supplier='供应商'])=>C.COLUMNS.map(k=>({t:k==='未交付数量'&&typeof qty==='number'?'n':'s',v:({'物料编码':code,'未交付数量':qty,'采购下单人':owner,'供应商简称':supplier,'SKU':'SKU-'+code,'物料名称':'物料'+code})[k]??''}))),counts:[],sources:[],warnings:[]};}
test('差异按物料汇总，保留多采购员及供应商，精确小数、新增、删除和零',()=>{
 const old=snapshot([['001',0.1],['001',0.2],['002',5],['003',0],['004',10]]);
 const now=snapshot([['001',0.3],['004',2,'甲','厂甲'],['004',3,'乙','厂乙'],['005',4],['006','']]);
 const diff=C.difference(old,now);assert.deepEqual(diff.map(r=>[r[2].v,r[5].v]),[['004',-5],['005',4],['002',-5]]);
 assert.equal(diff[0][0].v,'甲 / 乙');assert.equal(diff[0][1].v,'厂甲 / 厂乙');
 assert.deepEqual(C.difference(null,now),[]);
 const book=C.workbook({...now,differences:diff});assert.deepEqual(book.SheetNames,['汇总表']);assert.equal(book.Sheets.差异,undefined,'物料差异保留计算但不再生成独立sheet');assert.deepEqual(C.difference(old,now),diff);
});
test('首次基准、重复上传、历史推进及异常不修改旧快照',()=>{
 const a={filename:'a.xlsx',result:snapshot([['001',5]])},b={filename:'b.xlsx',result:snapshot([['001',3]])};
 const first=C.advance(null,a);assert.equal(first.previous,null);
 assert.equal(C.advance(first,{...a,filename:'副本.xlsx'}),first);
 const second=C.advance(first,b);assert.equal(second.previous,a);assert.equal(C.advance(second,b),second);
 const c={filename:'第三次',result:snapshot([['001',8]])},third=C.advance(second,c);assert.equal(third.current,c);assert.equal(third.previous,a,'普通上传只能更新本次，上一版固定');
 const fourth=C.advance(third,{filename:'第四次',result:snapshot([['001',10]])});assert.equal(fourth.previous,a);assert.equal(C.difference(fourth.previous.result,fourth.current.result)[0][5].v,5);
 assert.throws(()=>C.advance(second,{result:snapshot([['001','待定']])}),/不是有效数字/);
 assert.throws(()=>C.advance(second,{result:snapshot([['',2]])}),/物料编码为空/);
 assert.equal(second.current,b);assert.equal(second.previous,a);
 assert.deepEqual(C.difference(snapshot([['001',1]]),snapshot([['001','']])).map(r=>r[5].v),[-1]);
});
test('明确替换上一版只改变固定基准，保留本次；无效替换不改变两期',()=>{
 const current={filename:'本次.xlsx',savedAt:'2026-11-13T02:00:00Z',result:snapshot([['001',10]]),sourceBytes:new Uint8Array([1,2]).buffer};
 const previous={filename:'上周.xlsx',result:snapshot([['001',8]])},history={version:1,previous,current},original=structuredClone(history);
 const replacement={filename:'指定上一版.xlsx',result:snapshot([['001',0]])};
 const next=C.replacePrevious(history,replacement);
 assert.equal(next.current,current);assert.equal(next.previous,replacement);assert.deepEqual(history,original);
 assert.equal(C.difference(next.previous.result,next.current.result)[0][5].v,10);
 assert.equal(C.advance(next,{filename:'新的本次.xlsx',result:snapshot([['001',12]])}).previous,replacement);
 assert.equal(C.replacePrevious({version:1,previous:null,current},replacement).current,current);
 assert.throws(()=>C.replacePrevious(null,replacement),/先上传本次文件/);
 for(const rows of [[],[['001','待定']],[['',2]],[['001',Number.MAX_SAFE_INTEGER+1]]])assert.throws(()=>C.replacePrevious(history,{filename:'错误.xlsx',result:snapshot(rows)}),/数据|数字|物料编码|范围/);
 assert.deepEqual(history,original);
});

test('姓名日期后缀、三列映射、缺列留空及旧历史兼容',()=>{
 const w=fixture();w.Sheets['邢芳芳1017']=w.Sheets.邢芳芳;delete w.Sheets.邢芳芳;
 const s=w.Sheets['邢芳芳1017'];s.B2.v='OA备货流程号';s.A3={t:'s',v:'CGDD001'};s.B3={t:'s',v:'OA001'};s.C3={t:'n',v:46275};
 const r=C.merge(w),row=r.rows[4];assert.equal(row[21].v,'OA001');assert.equal(row[22].v,'CGDD001');assert.equal(X.SSF.format(row[20].z,row[20].v),'2026年9月');
 assert.equal(r.sources[4].sheet,'邢芳芳1017');
 for(const col of ['A','B','C'])delete s[col+'2'];const missing=C.merge(w);assert.deepEqual(missing.rows[4].slice(20).map(c=>c.v),['','无','','']);assert.equal(missing.warnings.length,3);
 const old={...r,rows:r.rows.map(row=>row.slice(0,20))};assert.deepEqual(C.difference(old,r),[]);assert.doesNotThrow(()=>C.workbook(old));
 w.Sheets.邢芳芳=s;assert.throws(()=>C.merge(w),/多个工作表/);delete w.Sheets.邢芳芳;w.Sheets['邢芳芳备份']=s;delete w.Sheets['邢芳芳1017'];assert.throws(()=>C.merge(w),/缺少工作表/);
});

test('陆续交货取自然月末，内部真实日期导出为完整年月日文本',()=>{
 const formatted=(value,year)=>{const c=C.dateCell({v:value},false,year);return X.SSF.format(c.z,c.v);};
 assert.equal(formatted('10月陆续交货',2026),'2026年10月31日');
 assert.equal(formatted(' 4月 陆续交货 ',2026),'2026年4月30日');
 assert.equal(formatted('2月陆续交货',2026),'2026年2月28日');
 assert.equal(formatted('2028年2月陆续交货',2026),'2028年2月29日');
 assert.equal(formatted('12月陆续交货',2026),'2026年12月31日');
 for(const v of ['0月陆续交货','13月陆续交货','10月中旬','10月陆续交货待确认'])assert.ok(C.dateCell({v},false,2026).invalid);
 const w=fixture();w.Sheets.徐英.G3={t:'s',v:'2月陆续交货'};
 const r=C.merge(w,'订单履约明细跟进表截止2028.2.1更新版.xlsx');
 assert.equal(r.warnings.length,0);assert.equal(w.Sheets.徐英.G3.v,'2月陆续交货');
 const saved=X.read(X.write(C.workbook(r),{type:'buffer',bookType:'xlsx'}),{cellNF:true});
 const cell=saved.Sheets.汇总表.T2;
 assert.equal(cell.t,'s');assert.equal(cell.z,'@');assert.equal(cell.v,'2028年2月29日');
});

test('相同汇总补存或更新原文件时不推进对比基准',()=>{
 const result=C.merge(fixture()),previous={filename:'上次',result};
 const current={filename:'本次',result},history={version:1,previous,current};
 const next={...current,sourceBytes:new Uint8Array([1,2]).buffer};
 const upgraded=C.advance(history,next);assert.equal(upgraded.previous,previous);assert.equal(upgraded.current,next);
 assert.equal(C.advance(upgraded,{...next,sourceBytes:new Uint8Array([1,2]).buffer}),upgraded);
 const changed={...next,sourceBytes:new Uint8Array([1,3]).buffer};
 assert.equal(C.advance(upgraded,changed).current,changed);
 assert.equal(C.advance(upgraded,changed).previous,previous);
});

test('孙立柱按履约表头参与汇总，兼容改名和 QA 备货列，保留空白与零值',()=>{
 const book=fixture(),name='孙立柱1230已更新';
 const headers=C.COLUMNS.map(k=>k==='OA备货单号'?'QA备货流程号':k);
 const row=headers.map(k=>({'物料编码':'001','QA备货流程号':'MDST-WCBH20261228001','未交付数量':1000,'已发货数量':0})[k]??'');
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([['标题'],headers,row]),name);
 const result=C.merge(book),summary=C.summaryRows(result.rows,result.sources);
 assert.equal(result.rows.length,9);
 assert.deepEqual(result.counts.at(-1),{sheet:name,count:1});
 assert.deepEqual(result.sources.at(-1),{sheet:name,row:3});
 assert.equal(summary.at(-1)[0].v,'孙立柱');
 assert.equal(summary.at(-1)[6].v,'MDST-WCBH20261228001');
 assert.deepEqual(result.rows.at(-1).slice(10,16).map(c=>c.v),[1000,'','','','',0]);
 assert.deepEqual(C.currentScope(result).counts,result.counts);
 assert.equal(C.currentScope(result).rows.length,9);
 book.Sheets.孙立柱=book.Sheets[name];assert.throws(()=>C.merge(book),/孙立柱：匹配到多个工作表/);
 delete book.Sheets.孙立柱;delete book.Sheets[name].K2;assert.throws(()=>C.merge(book),/缺少列“未交付数量”/);
});

test('邢芳芳1230已更新按邢芳芳汇总，保留原始来源；与孙立柱各计一次',()=>{
 const book=fixture(),title='邢芳芳1230已更新';
 book.Sheets[title]=book.Sheets.邢芳芳;delete book.Sheets.邢芳芳;
 book.SheetNames=Object.keys(book.Sheets);
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([C.COLUMNS,C.COLUMNS.map(k=>k==='物料编码'?'S001':k==='未交付数量'?2:'')]),'孙立柱');
 const result=C.merge(book),sheet=C.workbook(result).Sheets.汇总表,rows=X.utils.sheet_to_json(sheet);
 assert.equal(rows.length,9);
 assert.equal(rows.filter(row=>row.采购跟单员==='邢芳芳').length,2);
 assert.deepEqual(rows.filter(row=>row.采购跟单员==='孙立柱').map(row=>row.物料编码),['S001']);
 assert.equal(result.sources[4].sheet,title);
 book.Sheets.邢芳芳=book.Sheets[title];
 assert.throws(()=>C.merge(book),/邢芳芳：匹配到多个工作表/);
});

test('孙立柱旧版采购订单和说明页保留原样，不计入履约；旧缓存只补缺失明细一次',()=>{
 const book=fixture(),old=C.merge(book);
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([['原说明']]),'孙立柱1023');
 X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([['事业部','物料编码','采购数量','剩余入库数量'],['国内事业部','001',28,15]]),'孙立柱');
 assert.deepEqual(C.merge(book),old);
 assert.equal(book.Sheets.孙立柱.D2.v,15);
 const snapshot={result:old,filename:'旧版.xlsx'};
 assert.equal(C.includeSavedBuyer(snapshot,book),old);
 book.Sheets.孙立柱=X.utils.aoa_to_sheet([C.COLUMNS,C.COLUMNS.map(k=>({'物料编码':'002','未交付数量':7})[k]??'')]);
 snapshot.sourceBytes=X.write(book,{type:'array',bookType:'xlsx'});
 const restored=C.includeSavedBuyer(snapshot);
 assert.equal(old.rows.length,8);assert.equal(restored.rows.length,9);
 assert.equal(restored.rows.at(-1)[10].v,7);
 assert.equal(C.includeSavedBuyer({...snapshot,result:restored}),restored);
 assert.deepEqual(C.difference(restored,C.merge(book)),[]);
});

test('汇总23列按指定顺序，月份及OA字段对应，旧缓存缺月份不借用下单日期',()=>{
 const expected=['采购跟单员','事业部','销售分渠道','运营','下单月份','采购订单号','OA流程号','供应商简称','产品线','系列','物料编码','SKU','物料名称','未交付数量','已下单未备料未生产','已备料未生产','生产中产品','完工未发产品','已发货数量','合同约定交期','生产中交付时间','为生产预计交付时间','是否正常履约'];
 const w=fixture();w.Sheets.徐英.X3={t:'s',v:'2026年10月23日'};w.Sheets.徐英.B2.v='OA流程号';w.Sheets.徐英.B3.v='OA123';
 const result=C.merge(w),book=C.workbook(result),sheet=book.Sheets.汇总表;
 assert.deepEqual(X.utils.sheet_to_json(sheet,{header:1})[0],expected);
 assert.equal(X.SSF.format(sheet.E2.z,sheet.E2.v),'2026年10月');
 assert.equal(sheet.G2.v,'OA123');assert.equal(sheet.K2.v,'00123');assert.equal(sheet.N2.v,0);
 const oldRow=structuredClone(result.rows[0]);oldRow[20]={t:'s',v:''};assert.equal(C.summaryRows([oldRow])[0][4].v,'');assert.equal(C.summaryRows([result.rows[0].slice(0,23)])[0][4].v,sheet.E2.v);
});

test('采购订单号紧邻OA前，保留前导零、空白、斜杠、零与多单号，缺列和旧缓存不借用OA',()=>{
 const book=fixture(),values=['0000123','/','',0];
 for(const [i,name]of C.SHEETS.entries()){
  book.Sheets[name].A3={t:typeof values[i]==='number'?'n':'s',v:values[i]};
  book.Sheets[name].A4={t:'s',v:'CGDD001、CGDD002'};book.Sheets[name].B3={t:'s',v:'OA-'+i};
 }
 const source=structuredClone(book),result=C.merge(book),before=structuredClone(result);
 const preview=C.summaryRows(result.rows,result.sources),sheet=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true}).Sheets.汇总表;
 assert.equal(sheet.F1.v,'采购订单号');assert.equal(sheet.G1.v,'OA流程号');
 for(const [i,value]of values.entries()){
  const r=i*2;assert.deepEqual(preview[r][5],{t:'s',v:String(value),z:'@'});
  assert.equal(sheet['F'+(r+2)].v,String(value));assert.equal(sheet['F'+(r+2)].t,'s');assert.equal(sheet['F'+(r+2)].z,'@');
  assert.equal(sheet['G'+(r+2)].v,'OA-'+i);assert.equal(sheet['F'+(r+3)].v,'CGDD001、CGDD002');
 }
 assert.deepEqual(book,source);assert.deepEqual(result,before);
 book.Sheets.徐英.A2.v='其他说明';const missing=C.merge(book);
 assert(missing.warnings.some(w=>w.includes('缺少列“采购订单号”')));
 assert.equal(C.summaryRows(missing.rows,missing.sources)[0][5].v,'');
 const oldRow=result.rows[0].slice(0,22);assert.equal(C.summaryRows([oldRow])[0][5].v,'');assert.equal(C.summaryRows([oldRow])[0][6].v,'OA-0');
});

test('四人月份按各自表头读取，汇总日期和其他非数量列为文本，内部日期保持可校准数值',()=>{
 const book=X.utils.book_new(),months=['2025-11',46275,'历史订单','/'];
 for(const [i,name] of C.SHEETS.entries()){
  const columns=C.COLUMNS.filter(k=>k!=='下单日期'),headers=columns.slice(i*3).concat(columns.slice(0,i*3));
  const row=headers.map(k=>k==='下单月份'?months[i]:k==='运营'?101:k==='物料编码'?'000123':k==='SKU'?'000SKU':k==='OA备货单号'?'0000123':C.QUANTITY_FIELDS.includes(k)?1:['合同约定交期','生产中交付时间','未生产预计交付时间'].includes(k)?'2026-10-23':'样例');
  X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,row]),name);
 }
 const original=structuredClone(book),result=C.merge(book),preview=C.summaryRows(result.rows,result.sources),saved=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true}).Sheets.汇总表;
 assert.deepEqual(preview.map(row=>X.SSF.format(row[4].z,row[4].v)),['2025年11月','2026年9月','2025年1月','2026年4月']);
 assert.deepEqual(result.warnings,[]);assert.deepEqual(book,original);
 for(let i=0;i<4;i++){
  const month=saved['E'+(i+2)];assert.equal(month.t,'s');assert.equal(month.z,'@');assert.equal(month.v,preview[i][4].v);assert.equal(result.rows[i][C.COLUMNS.indexOf('下单月份')].t,'n');
  for(const col of ['T','U','V'])assert.equal(saved[col+(i+2)].v,'2026年10月23日');
  for(let col=0;col<C.SUMMARY_COLUMNS.length;col++){if(col>=13&&col<=18)continue;const cell=saved[X.utils.encode_cell({r:i+1,c:col})];assert.equal(cell.t,'s');assert.equal(cell.z,'@');assert.equal(typeof cell.v,'string');assert.equal(preview[i][col].t,'s');assert.equal(preview[i][col].z,'@');assert.equal(preview[i][col].v,cell.v);}
  assert.equal(saved['D'+(i+2)].v,'101');
  for(const [col,value] of [['G','0000123'],['K','000123'],['L','000SKU']]){assert.equal(saved[col+(i+2)].t,'s');assert.equal(saved[col+(i+2)].v,value);}
 }
 assert.ok(C.workbook(result).Sheets.汇总表['!cols'][4].wch>=14);
});

test('汇总数量显示整数，保留负数和原始精度，空白仍为空白',()=>{
 const result=snapshot([['MAT',0],['EMPTY','']]),values=[0,-7,1.25,1e-7,-0.0000012,10];
 values.forEach((v,i)=>result.rows[0][10+i]={t:typeof v==='number'?'n':'s',v,z:'General'});
 const original=structuredClone(result),preview=C.summaryRows(result.rows,result.sources)[0],sheet=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true,sheetStubs:true}).Sheets.汇总表;
 const formats=Array(6).fill('0'),display=['0','-7','1','0','0','10'];
 for(let i=0;i<6;i++){const cell=sheet[X.utils.encode_cell({r:1,c:13+i})];assert.equal(cell.t,'n');assert.equal(cell.v,values[i]);assert.equal(cell.z,formats[i]);assert.equal(C.formatCell(cell),display[i]);assert.equal(preview[13+i].z,cell.z);assert.equal(C.formatCell(preview[13+i]),display[i]);}
 const empty=C.summaryRows(result.rows,result.sources)[1][13];assert.equal(empty.v,'');assert.notEqual(empty.t,'n');assert.ok(sheet.N3==null||sheet.N3.v==='');assert.deepEqual(result,original);
});

test('旧缓存月份在显示时规范化，不改记录、数量、差异或历史基准',()=>{
 const current={filename:'本次.xlsx',result:snapshot([['MAT',5]])},previous={filename:'上次.xlsx',result:snapshot([['MAT',7]])},history={version:1,current,previous};
 current.result.differences=C.difference(previous.result,current.result);const diffBefore=structuredClone(current.result.differences);
 for(const [value,expected] of [[46275,'2026年9月'],['2026-10-23','2026年10月'],['2025-11','2025年11月'],['历史订单','2025年1月'],['/','2026年4月'],['',''],['2026-13','2026-13']]){
  current.result.rows[0][20]={t:typeof value==='number'?'n':'s',v:value,z:'General'};const before=structuredClone(history),preview=C.summaryRows(current.result.rows),cell=preview[0][4],book=C.workbook(current.result);
  assert.equal(cell.z?X.SSF.format(cell.z,cell.v):cell.v,expected);assert.deepEqual(history,before);assert.equal(C.advance(history,{...current}),history);assert.equal(book.Sheets.差异,undefined);assert.deepEqual(C.difference(previous.result,current.result),diffBefore);
 }
 const source=fixture();source.Sheets.徐英.C3={t:'s',v:'2026-13'};source.Sheets.徐英.C4={t:'s',v:''};const result=C.merge(source);
 assert.equal(C.summaryRows(result.rows,result.sources)[0][4].v,'2026-13');assert.equal(C.summaryRows(result.rows,result.sources)[1][4].v,'');assert.ok(result.warnings.some(w=>w.includes('徐英!C3')&&w.includes('2026-13')));
});

function reviewFixture(records){
 const book=X.utils.book_new();
 for(const [i,person] of C.SHEETS.entries()){
  const columns=C.COLUMNS.slice(i*5).concat(C.COLUMNS.slice(0,i*5));
  const rows=records.filter((_,index)=>index%4===i).map((value,index)=>columns.map(field=>({'采购下单人':'表内其他人','事业部':'海外事业一部','销售分渠道':'海外事业一部','下单日期':'2026-10-01','物料编码':'000'+i+index,'未交付数量':1.25,...value})[field]??''));
  X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([columns.map(field=>field==='销售分渠道'?'销售分渠道部':field),...rows]),i===2?'邢芳芳1017':person);
 }
 return book;
}
const reviewObjects=rows=>rows.map(row=>Object.fromEntries(C.REVIEW_COLUMNS.map((key,i)=>[key,row[i].v])));
test('合并核对覆盖全部运营对应关系，不改原值，23列跟单员来自完整工作表名',()=>{
 const groups=[['倪芷涵 王程','海外事业一部*欧洲部*亚马逊英国组'],['雷维明 王青萍 胡鑫敏 富晓霞 范俊 赵雅杰 张梦露','海外事业一部*欧洲部*亚马逊欧盟组'],['金何强 王鑫','海外事业一部*多渠道部'],['薛文乐 赵恬幸','海外事业一部*美洲部']];
 const records=groups.flatMap(([names,channel])=>names.split(' ').map(name=>({'运营':name,expected:channel}))),book=reviewFixture(records),before=structuredClone(book),result=C.merge(book),original=structuredClone(result);
 const audit=reviewObjects(C.reviewRows(result,{checks:[],issues:[]}));
 for(const record of records){const found=audit.find(row=>row.运营===record.运营&&row.核对字段==='销售分渠道');assert.equal(found.建议值,record.expected);assert.match(found.需要处理,/核实.*修改源表/);assert.equal(found.原值,'海外事业一部');}

 assert.deepEqual(book,before);assert.deepEqual(result,original);
 const summary=C.summaryRows(result.rows,result.sources);assert.equal(C.SUMMARY_COLUMNS.length,23);assert.equal(C.SUMMARY_COLUMNS[0],'采购跟单员');
 assert.deepEqual(summary.map(row=>row[0].v),result.sources.map(source=>source.sheet));assert(summary.some(row=>row[0].v==='邢芳芳1017'));assert(!summary.some(row=>row[0].v==='表内其他人'));
 for(const record of records){record.销售分渠道=record.expected;record.事业部=record.expected.split('*')[0];}
 assert.deepEqual(C.reviewRows(C.merge(reviewFixture(records)),{checks:[],issues:[]}),[]);
});
test('所有日期检查空白，10月边界起检查渠道；未知运营不猜测，不匹配部分姓名',()=>{
 const inputs=[
  {'物料编码':'before','下单日期':'2026-09-30','运营':'倪芷涵'},
  {'物料编码':'cutoff','下单日期':'2026-10-01','运营':' 倪 芷 涵 '},
  {'物料编码':'after','下单日期':'2026-11-01','运营':'薛文乐'},
  {'物料编码':'blank','下单日期':'2025-11-01','事业部':' ','销售分渠道':'\n'},
  {'物料编码':'unknown','运营':'倪芷涵、王程'},
  {'物料编码':'validUnknown','运营':'未配置','销售分渠道':'海外事业一部*美洲部'},
  {'物料编码':'constructor','运营':'constructor'},
  {'物料编码':'other','事业部':'海外事业二部','销售分渠道':'海外事业二部','运营':'未配置'}
 ];
 const rows=reviewObjects(C.reviewRows(C.merge(reviewFixture(inputs)),{checks:[],issues:[]}));
 assert(!rows.some(row=>['before','validUnknown','other'].includes(row.物料编码)));
 assert.equal(rows.find(row=>row.物料编码==='cutoff').建议值,'海外事业一部*欧洲部*亚马逊英国组');
 assert.equal(rows.find(row=>row.物料编码==='after').建议值,'海外事业一部*美洲部');
 assert.equal(rows.filter(row=>row.物料编码==='blank').length,2);
 for(const code of ['unknown','constructor'])assert.equal(rows.find(row=>row.物料编码===code).建议值,'');
});
test('日期优先、月份回退、无效日期和范围冲突都明确报告，保留原日期',()=>{
 const inputs=[
  {'物料编码':'month','下单日期':'','下单月份':'2026-10','运营':'倪芷涵'},
  {'物料编码':'date','下单日期':'2026-10-31','下单月份':'2026-11','运营':'王程'},
  {'物料编码':'conflict','下单日期':'2026-09-30','下单月份':'2026-10','运营':'王程'},
  {'物料编码':'badDate','下单日期':'待定','下单月份':'2026-10','运营':'王程'},
  {'物料编码':'badMonth','下单日期':'2026-10-01','下单月份':'2026-13','运营':'王程'},
  {'物料编码':'empty','下单日期':'','下单月份':'','运营':'王程'},
  {'物料编码':'old','下单日期':'','下单月份':'历史订单','运营':'王程'},
  {'物料编码':'slash','下单日期':'','下单月份':'/','运营':'王程'}
 ];
 const result=C.merge(reviewFixture(inputs)),before=structuredClone(result),rows=reviewObjects(C.reviewRows(result,{checks:[],issues:[]}));
 for(const code of ['month','date'])assert(rows.some(row=>row.物料编码===code&&row.建议值==='海外事业一部*欧洲部*亚马逊英国组'));
 for(const code of ['conflict','badDate','badMonth','empty']){const issues=rows.filter(row=>row.物料编码===code);assert.equal(issues.length,1);assert.equal(issues[0].核对类型,'日期范围');assert.equal(issues[0].建议值,'');}
 for(const code of ['old','slash'])assert(!rows.some(row=>row.物料编码===code));assert.deepEqual(result,before);
});
test('下单月份单个短横线不进入核对时间或日期提示，其他核对及原值保留',()=>{
 const inputs=[
  {'物料编码':'dash','下单日期':'','下单月份':'-'},
  {'物料编码':'dated','下单日期':'2026-10-01','下单月份':'-','运营':'王程'},
  {'物料编码':'padded','下单日期':'','下单月份':' - ','事业部':'','销售分渠道':''},
  {'物料编码':'badDate','下单日期':'待定','下单月份':'-'},
  {'物料编码':'empty','下单日期':'','下单月份':''},
  {'物料编码':'badMonth','下单日期':'2026-10-01','下单月份':'2026-13'},
  {'物料编码':'dashDate','下单日期':'-','下单月份':'2026-10'},
  {'物料编码':'longDash','下单日期':'','下单月份':'—'}
 ];
 const book=reviewFixture(inputs),result=C.merge(book),before=structuredClone(result);
 const audit=C.reviewRows(result,{checks:[{sheet:'合计',field:'未交付数量',sourceTotal:10,summaryTotal:10,difference:0,status:'通过'}],issues:[{sheet:'徐英',cell:'K2',field:'未交付数量',message:'测试数量异常'}]}),rows=reviewObjects(audit);
 for(const code of ['dash','dated','padded'])assert(!rows.some(row=>row.物料编码===code&&row.核对类型==='日期范围'));
 assert(rows.some(row=>row.物料编码==='dated'&&row.建议值==='海外事业一部*欧洲部*亚马逊英国组'));
 assert.equal(rows.filter(row=>row.物料编码==='padded'&&row.核对类型==='事业部／渠道').length,2);
 for(const code of ['badDate','empty','badMonth','dashDate','longDash'])assert(rows.some(row=>row.物料编码===code&&row.核对类型==='日期范围'));
 assert.match(rows.find(row=>row.物料编码==='badDate').需要处理,/下单日期无法识别/);
 assert(!rows.some(row=>/下单月份：\s*-/.test(row.下单时间)));
 assert(rows.some(row=>row.物料编码==='dash'&&row.核对类型==='数量／转换异常'));
 assert(rows.some(row=>row.核对类型==='数量合计'&&row.汇总合计===10));
 assert.deepEqual(result,before);
 const output=X.read(X.write(C.workbook({...result,review:audit}),{type:'buffer',bookType:'xlsx'}));
 for(const [code,value]of [['dash','-'],['dated','-'],['padded',' - ']]){const index=result.rows.findIndex(row=>row[7].v===code);assert.equal(output.Sheets.汇总表['E'+(index+2)].v,value);}
 assert.deepEqual(output.SheetNames,['汇总表']);
});
test('页面仍核对数量合计和单元格异常，下载不生成合并核对',()=>{
 const V=require('../fulfillment-validation.js'),book=reviewFixture([{}, {}, {}, {}]),result=C.merge(book);result.rows[0][C.COLUMNS.indexOf('未交付数量')].v=9;
 const check=V.validate(book,result,C);assert.equal(check.passed,false);result.review=C.reviewRows(result,check);result.differences=[];
 const objects=reviewObjects(result.review),totals=objects.filter(row=>row.核对类型==='数量合计');assert.equal(totals.length,30);assert.equal(totals.filter(row=>row.来源工作表==='合计').length,6);
 assert(totals.some(row=>row.原表合计===1.25&&row.汇总合计===9&&row.差额===7.75&&row.结果==='不一致'));
 const issue=objects.find(row=>row.核对类型==='数量／转换异常');assert.equal(issue.来源工作表,'徐英');assert.equal(issue.来源位置,'K2');assert.match(issue.需要处理,/修正后重新上传/);
 const output=X.read(X.write(C.workbook(result),{type:'buffer',bookType:'xlsx'}),{cellNF:true});assert.deepEqual(output.SheetNames,['汇总表']);
});
test('销售分渠道部别名不能将失效公式当作无关辅助列丢弃，重名表头仍拦截',()=>{
 const V=require('../fulfillment-validation.js'),book=reviewFixture([{}]);book.Sheets.徐英.C2={t:'n',v:0,f:'#REF!'};
 const materialized=V.materialize(book);assert(materialized.issues.some(issue=>issue.sheet==='徐英'&&issue.cell==='C2'));assert.equal(materialized.book.Sheets.徐英.C2.f,'#REF!');
 book.Sheets.徐英.Y1={t:'s',v:'销售分渠道'};book.Sheets.徐英['!ref']='A1:Y2';assert.throws(()=>C.merge(book),/重复列“销售分渠道”/);
});

test('事业部只允许七项，历史名称归并，运营和物料规则不受日期限制，不改原始行',()=>{
 const allowed=['供应链管理中心','国内事业部','海外事业二部','海外事业一部','品牌市场部','全球招商事业部','销售部-工厂'];
 assert.deepEqual(C.DIVISIONS,allowed);
 const examples=[...allowed,...['DME BU','DME事业部*DME美国','全球招商部','全球招商二部','供应链管理中心-海外事业二部','国内事业部','全球招商二部','/','','全球招商部附属']];
 const data=examples.map((name,index)=>({'事业部':name,'物料编码':String(index),'下单日期':'2025-10-01',
  '运营':index===12?'王志豪':'其他','物料名称':index===13?'样品夕阳岁月系列':'普通品','销售分渠道':'原渠道'}));
 const merged=C.merge(reviewFixture(data)),before=structuredClone(merged);
 const first=C.classifyDivisions(merged);
 assert.deepEqual(first.divisionReview.map(r=>r.original).sort(),['','/','全球招商部附属']);
 const choices=new Map(first.divisionReview.map(r=>[r.index,'销售部-工厂']));
 const fixed=C.classifyDivisions(merged,choices);
 const rows=C.summaryRows(fixed.rows,fixed.sources).sort((a,b)=>Number(a[10].v)-Number(b[10].v));
 assert.deepEqual(rows.map(r=>r[1].v),[...allowed,...Array(4).fill('全球招商事业部'),'供应链管理中心','海外事业一部','全球招商事业部',...Array(3).fill('销售部-工厂')]);
 assert(rows.every((r,i)=>r[2].v===(i===12?'海外事业一部*多渠道部':'原渠道')));
 assert.deepEqual(merged,before);
 const wrong=new Map([[first.divisionReview[0].index,'不允许']]);
 assert(C.classifyDivisions(merged,wrong).divisionReview.every(r=>r.division===''));
 const w=C.workbook(fixed);
 assert.deepEqual(X.utils.sheet_to_json(w.Sheets.汇总表).map(r=>r.事业部),fixed.rows.map(r=>r[1].v));
});

test('物料名称含夕阳岁月时优先归国内事业部，即使运营为王志豪',()=>{
 const data=C.merge(reviewFixture([{'运营':'王志豪','物料名称':'夕阳岁月-样品','事业部':'海外事业一部'}]));
 const result=C.classifyDivisions(data);
 assert.equal(result.divisionReview.length,0);
 assert.equal(result.rows[0][1].v,'国内事业部');
 assert.equal(C.summaryRows(result.rows,result.sources)[0][1].v,'国内事业部');
 assert.equal(C.seriesComparison(null,result,true)[0][1].v,'国内事业部');
 assert.equal(data.rows[0][1].v,'海外事业一部');
});

test('殷亚星、王志豪按运营和物料共同归属，覆盖花名册，两期使用同一规则并保留原渠道匹配依据',()=>{
 const D=require('../fulfillment-dimensions.js');
 const names=['王志豪','殷亚星'],multi='海外事业一部*多渠道部',old='国内事业部*TEMU业务部';
 const records=names.flatMap(运营=>['夕阳岁月款','普通款'].map(物料名称=>({运营,物料名称,事业部:'国内事业部',销售分渠道:old})));
 records.push({运营:'回晓玲',物料名称:'夕阳岁月款',事业部:'全球招商事业部',销售分渠道:'全球招商事业部*业务一部'});
 const input=C.merge(reviewFixture(records)),before=structuredClone(input);
 const roster={byName:new Map(names.map(n=>[n,[{values:['国内事业部']}]]))};
 const fixed=C.classifyDivisions(D.apply(input,{roster}));
 assert.deepEqual(input,before);
 for(const r of fixed.rows){
  if(r[3].v==='回晓玲'){assert.deepEqual(r.slice(1,3).map(c=>c.v),['全球招商事业部','全球招商事业部*业务一部']);continue;}
  assert.deepEqual(r.slice(1,3).map(c=>c.v),r[9].v==='普通款'?['海外事业一部',multi]:['国内事业部','国内事业部']);
  assert.equal(r[2].sourceChannel,old);
 }
 const previous=C.classifyDivisions(C.merge(reviewFixture(records.map(r=>names.includes(r.运营)?{...r,销售分渠道:'',事业部:'/'}:r))));
 assert.deepEqual(C.seriesComparison(previous,fixed,true),[]);
});

test('李佳艳按实际下单日区分9月7日前后，月份不足以判断时只采用原有效渠道或本次选择',()=>{
 const us='海外事业一部*美洲部',multi='海外事业一部*多渠道部';
 const cases=[['2026-09-06','2026年12月',multi,us],[C.dateCell({v:'2026-09-07'}).v,'',us,multi],['','2026-08','',us],
  ['','2026-10','/',multi],['','2026-09',multi,multi],['2026年9月','','',''],['','','未知渠道',''],['异常','2026-09','/','']];
 const input=C.merge(reviewFixture(cases.map(([下单日期,下单月份,销售分渠道],i)=>({运营:'李佳艳',物料编码:String(i),下单日期,下单月份,销售分渠道}))));
 const first=C.classifyDivisions(input);
 assert.deepEqual(first.rows.map(row=>row[2].v),first.rows.map(row=>cases[Number(row[7].v)][3]));
 assert.equal(first.divisionReview.length,3);
 assert(first.divisionReview.every(r=>r.needsChannel&&!r.needsDivision&&r.candidates.join()===us+','+multi));
 const choices=new Map(first.divisionReview.map(r=>[r.index,us]));
 const fixed=C.classifyDivisions(input,new Map(),{channelChoices:choices});
 assert(fixed.rows.every(row=>[us,multi].includes(row[2].v)));
});

test('渠道占位按事业部、运营和渠道表补齐，多渠道不按首行或多数猜测',()=>{
 const source=C.merge(reviewFixture([{事业部:'全球招商部',销售分渠道:'／'},{运营:'王鑫',销售分渠道:' '},{运营:'员工甲',销售分渠道:'/'},{运营:'员工乙',销售分渠道:'待核对'}]));
 const a='海外事业一部*美洲部',b='海外事业一部*多渠道部';
 const channels={byName:new Map([['员工甲',[{values:[a]}]],['员工乙',[{values:[a]},{values:[a]},{values:[b]}]]])};
 const result=C.classifyDivisions(source,new Map(),{channels});
 assert.deepEqual(result.rows.map(row=>row[2].v),['全球招商事业部',b,a,'']);
 assert.deepEqual(result.divisionReview.map(r=>r.operator),['员工乙']);
 assert.equal(C.classifyDivisions(source,new Map(),{channels,channelChoices:new Map([[3,'随意填']])}).rows[3][2].v,'');
});
