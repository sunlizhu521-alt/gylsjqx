const test=require('node:test'),assert=require('node:assert/strict');
const X=require('../vendor/xlsx.full.min.js'),C=require('../product-dimension-core.js');
const H=['物料编码','领星SKU','SKU','金蝶名称','金蝶创建时间','物料分组',...C.FIELD_HEADERS];
const M=['编码','领星SKU','SKU','名称','创建日期','物料分组'];
function book(headers,rows,date1904=false){const b=X.utils.book_new();X.utils.book_append_sheet(b,X.utils.aoa_to_sheet([headers,...rows]),'数据');b.Workbook={WBProps:{date1904}};return b;}
function old(code,sku,extra={}){const values={物料编码:code,领星SKU:sku,SKU:sku,金蝶名称:code,金蝶创建时间:'2024/01/01',物料分组:'测试组',销售产品线:'产品线甲',销售系列:'系列甲',销售产品分类:'全新品',场景分组:'场景甲',一级品类:'一级甲',二级分类:'二级甲',三级分类:'三级甲',型号:'型号-'+code,销售区域:'中国',财务加权平均价:0,...extra};return H.map(h=>values[h]??'');}
const material=(code,sku,name='新商品',group='测试组',date='2026/01/15')=>[code,sku,sku,name,date,group];
const analyze=(history,incoming,opts={})=>C.analyze(book(H,history),book(M,incoming),{asOfDate:'2026-11-14',...opts});
const get=(r,h)=>r.values[H.indexOf(h)];
const unchangedExceptDates=(actual,source)=>H.forEach((h,c)=>{if(!['当前日期','上架时间（月）','生命周期'].includes(h))assert.deepEqual(actual[c],source[c],h);});
const scooters='产品/电动代步车/电动代步车',wheelchairs='产品/轮椅/手动低靠背轮椅',lifts='产品/升降椅 移位机/升降椅 移位机';
test('同款七列分类可同时填写，跨顺序生效且不复制型号、价格和其他字段',()=>{
 const variants=['U48-A-BL','U48-A-PP','U48-A-RD','U480-A-RD','U48-PRO-A-BL','K1-U48-A-BL'];
 const input=variants.map(s=>material(s,s,'手动轮椅',wheelchairs));
 input.push(material('不同组','U48-A-BL','轮椅','其他分组'),material('无SKU','','U48手动轮椅',wheelchairs),
   ['冲突','U48-A-BL','D48-A-BL','手动轮椅','2025/01/01',wheelchairs]);
 const a=analyze([old('参照','REF')],input),base=C.resolve(a);
 const fields={销售产品线:'手动轮椅',销售系列:'系列A',销售产品分类:'全新品',场景分组:'九大产品线',一级品类:'轮椅',二级分类:'手动轮椅',三级分类:'低靠背轮椅'};
 const source={'U48-A-RD':{...fields,型号:'红款',财务加权平均价:0,品牌:'测试品牌',国家:'英国',销售区域:'欧洲'}};
 const r=C.resolve(a,source);
 for(const i of [1,2]){
   const target=r.rows[i],expected=base.rows[i].values.slice();
   for(const [field,value] of Object.entries(fields)){
     const col=H.indexOf(field);expected[col]=value;
     assert.equal(target.cells[col].v,value,field);
     assert.match(target.fields[field].reason,/U48-A-RD/);
     assert(!r.pendingFields.some(p=>p.code===target.code&&p.field===field));
   }
   assert.deepEqual(target.values,expected);
 }
 assert.equal(r.linkedFields,14);
 for(const [i,row] of r.rows.entries())if(i>=4)assert.deepEqual(row.values,base.rows[i].values,row.code);
 assert.equal(C.validateResult(a,r).length,0);
 assert.equal(get(C.resolve(a,{},{}).rows[1],'销售产品线'),'','不污染本轮历史学习');
 assert.deepEqual(C.resolve(a,source,{},new Map()).rows[1].values,base.rows[1].values,'显式批量填写不外溢');
 for(const invalid of ['','   ','待确认','0','/'])assert.equal(get(C.resolve(a,{'U48-A-RD':{销售产品线:invalid}}).rows[1],'销售产品线'),'');
});
test('同款分类按列识别来源、隔离冲突和手工清空，保留此前已确认的空白',()=>{
 const a=analyze([old('参照','REF')],['RD','BL','PP','BK'].map(s=>material(s,'U48-A-'+s,'轮椅',wheelchairs)));
 const edits={RD:{销售系列:'U48',一级品类:'轮椅'},BL:{一级品类:'其他类别',二级分类:'手动轮椅'},PP:{销售系列:''}};
 const r=C.resolve(a,edits),target=r.rows[4];
 assert.deepEqual(r.rows.slice(1).map(row=>get(row,'销售系列')),['U48','U48','','U48']);
 assert.deepEqual(r.rows.slice(1).map(row=>get(row,'一级品类')),['轮椅','其他类别','','']);
 assert.equal(get(target,'二级分类'),'手动轮椅');
 assert.match(target.fields.二级分类.reason,/U48-A-BL/);
 assert.match(target.fields.销售系列.reason,/U48-A-RD/);
 const keep={[C.rowKey(target)]:C.reviewToken(r,target)};
 const extra={场景分组:'场景A',三级分类:'低靠背'};
 const next=C.resolve(a,{...edits,RD:{...edits.RD,...extra}},keep);
 assert.deepEqual(next.linkConflicts,['一级品类']);
 for(const [field,value] of Object.entries(extra)) {
   assert.equal(get(next.rows[4],field),'');
   assert.equal(get(next.rows[3],field),value);
 }
 assert(!next.unresolved.some(item=>item.code==='BK'));
});
test('仅三级分类缺失也能联动，手工清空受保护，不增加必填项',()=>{
 const a=C.analyze(book(H,['BL','RD','PP'].map(s=>old(s,'U48-A-'+s,{物料分组:wheelchairs,三级分类:''}))));
 const base=C.resolve(a),id=i=>C.rowKey(base.rows[i]);
 assert.equal(base.pendingRows,0);
 const result=C.resolve(a,{[id(0)]:{三级分类:'低靠背'},[id(2)]:{三级分类:''}});
 assert.deepEqual(result.rows.map(row=>get(row,'三级分类')),['低靠背','低靠背','']);
 assert(result.rows[1].updatedColumns.includes(H.indexOf('三级分类')));
 assert.equal(result.pendingRows,0);assert.equal(result.canExport,true);
});
test('同分组 U48 的地区和颜色变体只补空白，原表已有值和规格保留',()=>{
 const variants=['A','Y','E'].flatMap(m=>['BL','RD','PP'].map(c=>`U48-${m}-${c}`));
 const original=variants.map(s=>old(s,s,{物料分组:wheelchairs,销售产品线:'',型号:s}));
 const a=C.analyze(book(H,original)),source=C.resolve(a).rows[1],key=C.rowKey(source);
 const r=C.resolve(a,{[key]:{销售产品线:'手动轮椅'}},{},new Map([[key,new Set(['销售产品线'])]]));
 assert.equal(r.linkedLines,8);assert.equal(r.pendingRows,0);assert.equal(r.canExport,true);
 assert.deepEqual(r.rows.map(x=>get(x,'型号')),variants);
 for(const row of r.rows)assert.equal(get(row,'销售产品线'),'手动轮椅');
 const keep=C.analyze(book(H,[...original,old('已填','U48-E-BK',{物料分组:wheelchairs,销售产品线:'原表值'})]));
 const preserved=C.resolve(keep,{[key]:{销售产品线:'手动轮椅'}});
 assert.equal(get(preserved.rows.at(-1),'销售产品线'),'原表值');
 assert.equal(preserved.linkedLines,0);
});
test('型号逐行按 SKU 去掉地区、保留颜色和规格，原型号和人工修改优先',()=>{
 const variants=['A','Y','E','US','UK','EU','CA'].flatMap(m=>['RD','BL','PP'].map(c=>`U48-${m}-${c}`));
 const input=variants.map(s=>material(s,s,'手动轮椅',wheelchairs));
 input.push(['规格','','u48-pro-y-bl','手动轮椅','2026/01/01',wheelchairs],
   ['单列','Z17-E-BK','','助行器','2026/01/01','产品/助行器/助行器']);
 const a=analyze([old('原有','U48-A-RD',{物料分组:wheelchairs,金蝶名称:'手动轮椅',型号:'原型号'}),
   old('空白','U48-E-PP',{物料分组:wheelchairs,型号:''})],input),r=C.resolve(a);
 assert.deepEqual(r.rows.map(x=>get(x,'型号')),['原型号','U48-PP',...variants.map(s=>'U48-'+s.split('-')[2]),'U48-PRO-BL','Z17-BK']);
 assert.match(r.rows[2].fields.型号.reason,/U48-A-RD/);
 assert(!r.pendingFields.some(p=>p.field==='型号'));
 const edited=C.resolve(a,{'U48-A-RD':{型号:'手动型号'},'U48-A-BL':{型号:''}});
 assert.deepEqual(edited.rows.slice(2,5).map(x=>get(x,'型号')),['手动型号','','U48-PP']);
 assert(edited.pendingFields.some(p=>p.code==='U48-A-BL'&&p.field==='型号'));
 assert.equal(C.validateResult(a,r).length,0);
});
test('型号不从冲突、缺失、不明标识、退回或配件 SKU 猜测颜色',()=>{
 const rows=['','0','U48-A','U48-A-XX','U48-OTHER-RD','U48-PJ-A-BL','RE-U48-A-RD','JZ-K1-U48-A-RD'].map((s,i)=>material('样本'+i,s,'轮椅',wheelchairs));
 rows.push(['冲突','U48-A-RD','U48-A-BL','手动轮椅','2026/01/01',wheelchairs],
   material('售后','U48-A-RD','售后配件','产品/售后包/轮椅售后包'),material('退回','U48-A-RD','二手轮椅',wheelchairs));
 const r=C.resolve(analyze([old('参照','REF')],rows));
 assert.equal(r.rows.length,rows.length+1);
 for(const row of r.rows.slice(1))assert.equal(get(row,'型号'),'',row.code);
});
test('型号去除地区时保留 U32 的座宽和 D74 的电池容量',()=>{
 const rows=[material('宽座','U32-W20-E-RD-C','自制U32手动轮椅红坐垫（欧盟）',wheelchairs),
   material('双锂','D74-Y-GN-18.6AH-X','D74绿色双锂手动折叠电动代步车（英国）',scooters)];
 const r=C.resolve(analyze([old('参照','REF')],rows));
 assert.deepEqual(r.rows.slice(1).map(row=>get(row,'型号')),['U32-W20-RD','D74-GN-18.6AH']);
});
test('同款联动跳过手动清空、已确认留空，人工冲突不猜测，确认令牌可复验',()=>{
 const a=analyze([old('参照','REF')],['RD','BL','PP','BK'].map(s=>material(s,'Z17-A-'+s,'助行器','产品/助行器/助行器')));
 const base=C.resolve(a),confirm={[C.rowKey(base.rows[2])]:C.reviewToken(base,base.rows[2])};
 const edits={RD:{销售产品线:'助行器'},PP:{销售产品线:''}};
 const r=C.resolve(a,edits,confirm);
 assert.deepEqual(r.rows.slice(1).map(x=>get(x,'销售产品线')),['助行器','','','助行器']);
 confirm[C.rowKey(r.rows[4])]=C.reviewToken(r,r.rows[4]);
 assert.deepEqual(C.unconfirmedRows(C.resolve(a,edits,confirm)).map(x=>x.code),['RD','PP']);
 const conflict=C.resolve(a,{...edits,BL:{销售产品线:'独立产品线'}});
 assert.deepEqual(conflict.rows.slice(1).map(x=>get(x,'销售产品线')),['助行器','独立产品线','','']);
 assert(conflict.unresolved.some(p=>p.code==='BK'&&p.field==='销售产品线'));
});
test('D55 keeps color, battery chemistry and capacity across markets; manual values and original rows win',()=>{
 const incoming=[];
 for(const [suffix,market] of [['XYSY','中国夕阳岁月'],['A','美国'],['Y','英国'],['E','欧洲']]){
  for(const [color,label] of [['SV','银'],['RD','红'],['GN','绿']]){
   for(const [battery,capacity] of [['L',6],['L',12],['L',20],['P',9]]){
    const variant=`D55-${color}-${battery}-${capacity}AH`;
    incoming.push([variant+'-'+suffix,'',variant+'-'+suffix,`D55标准${battery==='L'?'锂电':'铅酸'}版${capacity}AH${label}色老年代步车（${market}）`,'2026/01/01',scooters]);
   }
  }
 }
 const source=old('原记录',incoming[0][2],{物料分组:scooters,金蝶名称:incoming[0][3],型号:'原有型号',国家:'中国'});
 const a=analyze([source],incoming),r=C.resolve(a);
 unchangedExceptDates(r.rows[0].values,source);
 assert.equal(r.pendingRows,0);assert.equal(r.canExport,true);assert.equal(r.rows.length,49);
 for(const row of r.rows.slice(1)){
  assert.deepEqual(row.values.slice(6,9),['老年代步车','D55','全新品']);
  assert.deepEqual(row.values.slice(12,17),['九大产品线','代步车','代步车','代步车',row.code.split('-').slice(0,4).join('-')]);
  assert.equal(get(row,'品牌'),row.code.endsWith('XYSY')?'夕阳岁月':'');
 }
 const edit=C.resolve(a,{[incoming[0][0]]:{型号:'手动型号'},[incoming[1][0]]:{型号:''}});
 assert.equal(get(edit.rows[1],'型号'),'手动型号');assert.equal(get(edit.rows[2],'型号'),'');assert.equal(edit.pendingRows,1);
});
test('approved full SKU variants preserve combined capacity, PRO and color without needing history',()=>{
 const cases=[
  ['D74-A-GN-13.2AH-X','D74绿色6.6AH双锂手动折叠电动代步车',scooters,'D74','D74-GN-13.2AH','代步车'],
  ['D74-E-GN-19.6AH-X','D74绿色6.6/13AH双锂手动折叠电动代步车',scooters,'D74','D74-GN-19.6AH','代步车'],
  ['H46','H46美国三功能超低位护理床标准款','产品/护理床/电动护理床','H系列','H46','电动护理床'],
  ['U32-CA-PP-C','自制U32手动轮椅（加拿大）',wheelchairs,'U32','U32-PP','手动轮椅'],
  ['U12-CA-OG-C','自制U12运输轮椅（加拿大）',wheelchairs,'U12','U12-OG','手动轮椅'],
  ['AX15-PRO-CA-OG-X','AX15PRO 升降椅（加拿大）',lifts,'AX15','AX15-PRO-OG','升降椅'],
  ['AX35-PRO-CA-BE-X','AX35 PRO升降椅米色（加拿大）',lifts,'AX35','AX35-PRO-BE','升降椅'],
  ['AX35-UK-BK-X-JD','AX35手推款升降椅（英国）-健达',lifts,'AX35','AX35-BK','升降椅']
 ];
 const r=C.resolve(analyze([old('参考','REF')],cases.map(([s,n,g])=>material(s,s,n,g))));
 assert.equal(r.canExport,true);
 cases.forEach(([, , ,series,variant,category],i)=>{
  const row=r.rows[i+1];assert.deepEqual(['销售系列','型号','三级分类'].map(h=>get(row,h)),[series,variant,category]);
 });
});
test('E61 kit is a bed accessory, tubes and scooter spray/weld parts are generic after-sales items',()=>{
 const rows=[material('套装','E61-PJ-SBCXTZ','E61水泵冲洗套装','产品/其它非医疗类/其它类'),
  material('管','','圆管38*3.0*6000','原材料/钢材/圆管-81之前有留空'),
  ...['喷涂','焊接'].map(t=>material(t,'','D55代步车主车架'+t,'代步车'+t+'部件/车架模块'))];
 const r=C.resolve(analyze([old('参考','REF')],rows));
 assert.equal(r.canExport,true);assert.deepEqual(r.rows[1].values.slice(13,16),['配件','护理床配件','护理床配件']);
 for(const row of r.rows.slice(2))assert.deepEqual(row.values.slice(12,17),['其他','售后配件','售后配件','售后配件','售后配件']);
});
test('unrelated, conflicting, returned and incomplete SKUs do not acquire confirmed finished product defaults',()=>{
 const s='D55-SV-L-6AH-A',n='D55标准锂电版6AH银色老年代步车';
 const rows=[material('空','',n,scooters),material('零','D55-SV-L-0AH-A',n,scooters),material('冲突',s,n.replace('锂电','铅酸'),scooters),
  material('退回',s,'二手'+n,scooters),material('退回SKU','RE-'+s,n,scooters),material('换组',s,n,'其他分组'),
  material('其他规格','U32-CA-W20-BK-C','U32手动轮椅',wheelchairs),['SKU冲突',s,'D55-RD-L-6AH-A',n,'2026/01/01',scooters]];
 const r=C.resolve(analyze([old('参考','REF')],rows));
 assert.equal(r.pendingRows,rows.length);assert.equal(r.canExport,false);
 for(const row of r.rows.slice(1))assert.equal(get(row,'型号'),'');
});
test('explicit after-sales parts fill classifications without confirmation for existing and new rows',()=>{
 const families=[['护理床子零件','护理床配件'],['产品/售后包/轮椅售后包','轮椅车配件'],['助行器配件销售','助行器配件'],['产品/售后包/升降椅 移位机售后包','升降椅/移位机配件'],['防褥疮气床垫子零件','防褥疮气床垫配件'],['代步车涂装部件','电动代步车配件'],['标准件/垫片','售后配件']];
 for(const [group,category]of families){
  const source=old('旧配件','PART',{物料分组:group,销售产品线:'其他/配件',销售系列:'售后配件',销售产品分类:'其他/配件',场景分组:'',一级品类:'',二级分类:'',三级分类:'',型号:''});
  const a=analyze([source],[material('新增配件','','配件',group)]),r=C.resolve(a);
  assert.equal(r.canExport,true,group);assert.equal(r.pendingRows,0);assert.deepEqual(r.confirmations,{});
  for(const row of r.rows){
   assert.equal(C.afterSalesPart(row.values,H),true);assert.equal(get(row,'销售产品线'),'其他/配件');assert.equal(get(row,'销售系列'),'售后配件');assert.equal(get(row,'销售产品分类'),'其他/配件');
   assert.equal(get(row,'场景分组'),'其他');assert.equal(get(row,'一级品类'),category==='售后配件'?'售后配件':'配件');assert.equal(get(row,'二级分类'),category);assert.equal(get(row,'三级分类'),category);assert.equal(get(row,'型号'),'');
   assert.equal(row.fields.二级分类.method,'after-sales-rule');
  }
  assert.deepEqual(C.validateResult(a,r),[]);
 }
});
test('parts use explicit group before name and generic parts when the family cannot be determined',()=>{
 const records=[material('按名称','','轮椅售后配件','其他'),material('按分组','','护理床坐垫','轮椅子零件'),material('多用途','','护理床轮椅售后配件','其他')];
 const r=C.resolve(analyze([old('参考','REF')],records));
 assert.deepEqual(r.rows.slice(1).map(row=>get(row,'二级分类')),['轮椅车配件','轮椅车配件','售后配件']);assert.equal(r.canExport,true);
});
test('finished products and negative accessory names are not reclassified as after-sales parts',()=>{
 for(const extra of [{金蝶名称:'带配件的成品'},{三级分类:'售后配件',物料分组:'轮椅售后包'},{销售系列:'U31',销售产品线:'',销售产品分类:'其他/配件'}]){
  const source=old('成品','SKU',extra),r=C.resolve(C.analyze(book(H,[source]),null,{asOfDate:'2026-11-14'}));
  assert.equal(C.afterSalesPart(r.rows[0].values,H),false);for(const h of ['销售产品线','销售系列','销售产品分类'])if(source[H.indexOf(h)])assert.equal(get(r.rows[0],h),source[H.indexOf(h)]);
 }
 for(const name of ['带配件的成品','不含售后配件','非售后配件','无需售后包']){
  const r=C.resolve(analyze([old('参考','REF')],[material('待确认','',name,'未知组')]));assert.equal(C.afterSalesPart(r.rows.at(-1).values,H),false);assert.equal(r.canExport,false);
 }
});
test('after-sales automation preserves source categories and manual edits and still checks invalid input',()=>{
 const source=old('原配件','PART',{销售产品线:'其他/配件',销售系列:'售后配件',销售产品分类:'其他/配件',物料分组:'轮椅子零件',一级品类:'人工品类',二级分类:'人工分类',三级分类:'',型号:''});
 const a=analyze([source],[material('新配件','','售后配件','未知组')]),r=C.resolve(a),key=C.rowKey(r.rows[0]);
 assert.equal(get(r.rows[0],'一级品类'),'人工品类');assert.equal(get(r.rows[0],'二级分类'),'人工分类');
 const edited=C.resolve(a,{[key]:{三级分类:'人工细类',型号:'保留型号'}});assert.equal(edited.canExport,true);assert.equal(get(edited.rows[0],'三级分类'),'人工细类');assert.equal(get(edited.rows[0],'型号'),'保留型号');
 for(const value of ['123','待确认','']){const changed=C.resolve(a,{'新配件':{二级分类:value}});assert.equal(changed.canExport,false);assert.equal(get(changed.rows.at(-1),'二级分类'),value);}
 const invalidDate=C.resolve(analyze([source],[material('新配件','','售后配件','未知组','2026-02-30')]));assert.equal(invalidDate.canExport,false);assert(invalidDate.pendingFields.some(field=>field.code==='新配件'&&field.field==='金蝶创建时间'));
});
test('exact SKU fills only new fields, does not copy old prices, records evidence and preserves old values',()=>{
 const source=old('旧编码','S-1',{品牌:'迈德斯特',是否正常备货:'正常备货',当前日期:1,生命周期:'原状态'}),a=analyze([source],[material('新增','S-1')]),r=C.resolve(a);
 assert.equal(r.canExport,true);assert.equal(r.pendingRows,0);unchangedExceptDates(r.rows[0].values,source);
 const n=r.rows[1];assert.equal(get(n,'销售产品线'),'产品线甲');assert.equal(get(n,'财务加权平均价'),'');assert.equal(get(n,'不含税结算价'),'');assert.equal(get(n,'品牌'),'迈德斯特');assert.equal(get(n,'是否正常备货'),'正常备货');
 assert.equal(n.fields.销售产品线.method,'history-sku');assert.deepEqual(n.fields.销售产品线.sourceRows,[2]);
 assert(C.EDITABLE_HEADERS.every(h=>n.fields[h]));assert.equal(get(n,'当前日期'),46340);assert.equal(get(n,'上架时间（月）'),'9个月');assert.equal(get(n,'生命周期'),'稳定期');
});
test('a stronger matching conflict awaits review with candidates instead of falling back to a convenient group',()=>{
 const a=analyze([old('a','S-1',{物料分组:'组甲',销售产品线:'甲'}),old('b','S-1',{物料分组:'组乙',销售产品线:'乙'}),old('c','S-2',{物料分组:'组三',销售产品线:'丙'})],[material('新','S-1','新商品','组三')]);
 const r=C.resolve(a),n=r.rows.at(-1);assert.equal(r.canExport,false);assert.equal(get(n,'销售产品线'),'');assert.deepEqual(n.fields.销售产品线.candidates.map(v=>v.value),['甲','乙']);assert(r.pendingFields.some(p=>p.code==='新'&&p.field==='销售产品线'));assert(!r.issues.some(i=>i.severity==='error'));
});
test('polluted numeric category values are not learned and zero/placeholder SKU never match',()=>{
 const a=analyze([old('a','S',{场景分组:1628.318}),old('b','S',{场景分组:'有效场景'}),old('zero',0,{物料分组:'不同组',销售产品线:'错误关联'})],[material('有SKU','S'),material('无SKU',0,'未知商品','未知组')]);
 const r=C.resolve(a);assert.equal(get(r.rows.find(x=>x.code==='有SKU'),'场景分组'),'有效场景');assert.equal(get(r.rows.find(x=>x.code==='无SKU'),'销售产品线'),'');
});
test('manual changes survive recalculation; empty is deliberate and invalid prices remain editable',()=>{
 const a=analyze([old('a','S')],[material('新','S')]);
 const r=C.resolve(a,{'新':{销售产品线:'',财务加权平均价:'abc',金蝶创建时间:'2026-06-14',当前日期:'1999-01-01'}}),n=r.rows.at(-1);
 assert.equal(r.canExport,false);assert.equal(get(n,'销售产品线'),'');assert.equal(n.fields.销售产品线.method,'manual');assert.equal(get(n,'财务加权平均价'),'abc');assert.equal(get(n,'上架时间（月）'),'5个月');assert.equal(get(n,'当前日期'),46340);assert.equal(r.pendingRows,1);assert(r.pendingFields.some(p=>p.field==='财务加权平均价'));
 const fixed=C.resolve(a,{'新':{销售产品线:'产品线甲',财务加权平均价:'0',金蝶创建时间:'2026-06-14'}});assert.equal(fixed.canExport,true);assert.equal(get(fixed.rows.at(-1),'财务加权平均价'),0);
});
test('manual product line and series recalculate dependent classifications',()=>{
 const a=analyze([old('a','S',{销售产品线:'升降椅',销售系列:'AX25',场景分组:'九大产品线',一级品类:'升降椅',二级分类:'升降椅'})],[material('新','','未知','无历史组')]);
 const r=C.resolve(a,{'新':{销售产品线:'升降椅',销售系列:'AX25'}}),n=r.rows.at(-1);assert.equal(get(n,'场景分组'),'九大产品线');assert.equal(get(n,'一级品类'),'升降椅');assert.equal(get(n,'二级分类'),'升降椅');
});
test('explicit country labels fill country/region while group alone cannot invent brand or stock',()=>{
 const a=analyze([old('旧','S',{品牌:'迈德斯特',国家:'英国',是否正常备货:'正常备货'})],[material('美','','新品（美国）'),material('英','','新品（英国）'),material('中','','新品国内')]),r=C.resolve(a);
 for(const [code,country,area]of [['美','美国','美国'],['英','英国','欧洲'],['中','中国','中国']]){const n=r.rows.find(x=>x.code===code);assert.equal(get(n,'国家'),country);assert.equal(get(n,'销售区域'),area);assert.equal(get(n,'品牌'),'');assert.equal(get(n,'是否正常备货'),'');}
});
test('return state directly uses the unique original model candidate without prefixes or paired-history gates',()=>{
 const history=[old('b1','M-BASE1',{型号:'MD-BASE1'}),old('b2','M-BASE2',{型号:'MD-BASE2'}),old('b3','M-BASE3',{型号:'MD-BASE3'}),old('r1','RE-M-BASE1',{型号:'RE-MD-BASE1',销售产品分类:'退回分类',三级分类:'退回三级'}),old('r2','RE-M-BASE2',{型号:'RE-MD-BASE2',销售产品分类:'退回分类',三级分类:'退回三级'})];
 let a=analyze(history,[material('新','RE-M-BASE3','全新换包装新品国内')]),r=C.resolve(a),n=r.rows.at(-1);
 assert.equal(r.canExport,true);assert.equal(get(n,'型号'),'MD-BASE3');assert.equal(get(n,'销售产品分类'),'退回分类');assert.equal(get(n,'三级分类'),'退回三级');assert.equal(get(n,'财务加权平均价'),'');
 a=analyze(history.slice(0,-1),[material('新','RE-M-BASE3')]);n=C.resolve(a).rows.at(-1);assert.equal(get(n,'型号'),'MD-BASE3');assert.match(n.fields.型号.reason,/候选原文/);
 history[4][H.indexOf('型号')]='RE-错误型号';a=analyze(history,[material('新','RE-M-BASE3')]);n=C.resolve(a).rows.at(-1);assert.equal(get(n,'型号'),'MD-BASE3');assert.match(n.fields.型号.reason,/候选原文/);
});
test('state classification conflicts require review while a unique model is filled',()=>{
 const history=[old('b','BASE'),old('r1','RE-X',{销售产品分类:'甲',三级分类:'退回'}),old('r2','RE-Y',{销售产品分类:'乙',三级分类:'退回'})];
 const a=analyze(history,[material('新','RE-BASE')]),r=C.resolve(a);assert.equal(r.canExport,false);assert(r.pendingFields.some(p=>p.field==='销售产品分类'));assert(!r.pendingFields.some(p=>p.field==='型号'));assert.equal(get(r.rows.at(-1),'型号'),'型号-b');
});
test('complete months and lifecycle boundaries use the fixed processing date',()=>{
 for(const [date,months,stage]of [['2026-05-14',6,'新品期'],['2026-05-15',5,'新品期'],['2024-11-14',24,'稳定期'],['2024-10-14',25,'衰弱期']]){
  const r=C.resolve(analyze([old('a','S')],[material('新','S','新','测试组',date)]));assert.equal(r.canExport,true);assert.equal(get(r.rows.at(-1),'上架时间（月）'),months+'个月');assert.equal(get(r.rows.at(-1),'生命周期'),stage);
 }
 const leap=C.resolve(analyze([old('a','S')],[material('新','S','新','测试组','2024-02-29')],{asOfDate:'2025-02-28'}));assert.equal(get(leap.rows.at(-1),'上架时间（月）'),'11个月');
 for(const date of ['2026-02-30','2026-11-15']){const r=C.resolve(analyze([old('a','S')],[material('新','S','新','测试组',date)]));assert.equal(r.canExport,false);assert(r.pendingFields.some(p=>p.field==='金蝶创建时间')); assert.equal(r.rows.length,2);assert(!r.issues.some(i=>i.severity==='error'));}
});
test('1904 dates are normalized and validation independently rejects forged completion',()=>{
 const d=book(H,[old('a','S')],true),m=book(M,[material('新','S','新','测试组','2026-01-15')]);
 const a=C.analyze(d,m,{asOfDate:'2026-11-14'}),r=C.resolve(a);assert.equal(r.canExport,true);assert.equal(get(r.rows.at(-1),'当前日期'),46340-1462);assert.deepEqual(C.validateResult(a,r),[]);
 const fake=structuredClone(r);fake.canExport=true;fake.rows.at(-1).isNew=false;fake.rows.at(-1).values[H.indexOf('销售区域')]='待确认';assert(C.validateResult(a,fake).length>0);
 for(const field of ['金蝶创建时间','当前日期']){const bad=structuredClone(r);bad.rows.at(-1).values[H.indexOf(field)]='2026-01-15';assert(C.validateResult(a,bad).some(e=>e.field===field));}
 const bad=structuredClone(r);bad.rows.at(-1).values[H.indexOf('上架时间（月）')]='999个月';assert(C.validateResult(a,bad).some(e=>e.field==='上架时间（月）'));
});
test('unmatched, indistinguishable and check-needed placeholders never satisfy a mandatory field',()=>{
 for(const placeholder of ['未匹配','无法区分','待核对']) {
  const a=analyze([old('旧','S',{销售系列:placeholder})],[material('新','S')]),r=C.resolve(a);
  assert.equal(get(r.rows.at(-1),'销售系列'),'');assert(r.pendingFields.some(p=>p.field==='销售系列'));
  const manual=C.resolve(a,{'新':{销售系列:placeholder}});assert.equal(manual.canExport,false);assert(manual.pendingFields.some(p=>p.field==='销售系列'));
  const forged=structuredClone(r);forged.canExport=true;forged.rows.at(-1).values[H.indexOf('销售系列')]=placeholder;assert(C.validateResult(a,forged).some(p=>p.field==='销售系列'));
 }
});
test('explicit other country names are facts, while regions still require unique historical evidence',()=>{
 for(const country of ['加拿大','俄罗斯','波兰','日本']) {
  const a=analyze([old('旧','S',{国家:'英国'})],[material('新','S','新商品（'+country+'）')]),n=C.resolve(a).rows.at(-1);
  assert.equal(get(n,'国家'),country);assert.equal(n.fields.国家.method,'derived');
 }
});
test('new prices stay empty even for exact SKU and near-zero old prices; whitespace is an intentional clear',()=>{
 const a=analyze([old('旧','S',{财务加权平均价:0,不含税结算价:1e-9,结算价:100})],[material('新','S')]);
 const r=C.resolve(a),n=r.rows.at(-1);for(const h of ['财务加权平均价','不含税结算价','结算价'])assert.equal(get(n,h),'');
 const cleared=C.resolve(a,{'新':{财务加权平均价:'   '}});assert.equal(cleared.canExport,true);assert.equal(cleared.pendingRows,0);assert.equal(get(cleared.rows.at(-1),'财务加权平均价'),'');
});
test('return fields and stock never borrow normal-state data when return history is absent',()=>{
 const a=analyze([old('base','BASE',{金蝶名称:'相同名称',是否正常备货:'正常备货'})],[material('新','RE-BASE','相同名称')]),r=C.resolve(a),n=r.rows.at(-1);
 assert.equal(get(n,'销售产品线'),'产品线甲');for(const h of ['销售产品分类','三级分类','是否正常备货'])assert.equal(get(n,h),'');assert.equal(get(n,'型号'),'型号-base');
 assert(r.pendingFields.some(p=>p.field==='销售产品分类'));assert(!r.pendingFields.some(p=>p.field==='三级分类'));
 const normal=analyze([old('returned','RE-S',{金蝶名称:'同名',销售产品分类:'退回',三级分类:'退回',型号:'RE-M',是否正常备货:'正常备货'})],[material('普通','S','同名')]);
 const output=C.resolve(normal).rows.at(-1);for(const h of ['销售产品分类','三级分类','型号','是否正常备货'])assert.equal(get(output,h),'');
});
test('restoring product line and series keeps precise SKU evidence above broader dependencies',()=>{
 const a=analyze([old('甲','SKU-A',{三级分类:'细类甲'}),old('乙','SKU-B',{三级分类:'细类乙'})],[material('新','SKU-A')]);
 assert.equal(get(C.resolve(a).rows.at(-1),'三级分类'),'细类甲');
 const restored=C.resolve(a,{'新':{销售产品线:'产品线甲',销售系列:'系列甲'}});
 assert.equal(restored.canExport,true);assert.equal(get(restored.rows.at(-1),'三级分类'),'细类甲');assert.equal(restored.rows.at(-1).fields.三级分类.method,'history-sku');
 const changed=C.resolve(a,{'新':{销售产品线:'不同产品线'}});assert.equal(changed.canExport,false);assert(!changed.pendingFields.some(p=>p.field==='三级分类'));assert.equal(get(changed.rows.at(-1),'三级分类'),'');
});
test('all named countries are collected before selecting a country or sales region',()=>{
 for(const name of ['商品美国、加拿大','商品英国、德国']) {
  const a=analyze([old('旧','S',{国家:'英国',销售区域:'欧洲'})],[material('新','S',name)]),r=C.resolve(a),n=r.rows.at(-1);
  assert.equal(get(n,'国家'),'');assert.equal(get(n,'销售区域'),'');assert(!r.pendingFields.some(p=>p.field==='销售区域'));assert.match(n.fields.销售区域.reason,/多个国家/);
 }
});
test('Indonesia aliases do not match India and explicit countries never fall back to a generic group region',()=>{
 const indian=old('印度旧','IND',{金蝶名称:'印度商品',销售区域:'印度'});
 for(const name of ['商品印度尼西亚','商品印尼']) {
  let a=analyze([indian],[material('新','NEW',name)]),r=C.resolve(a),n=r.rows.at(-1);
  assert.equal(get(n,'国家'),'印度尼西亚');assert.equal(get(n,'销售区域'),'');assert(!r.pendingFields.some(p=>p.field==='销售区域'));
  a=analyze([indian,old('印尼旧','IDN',{金蝶名称:'印尼商品',销售区域:'东南亚'})],[material('新','NEW',name)]);n=C.resolve(a).rows.at(-1);
  assert.equal(get(n,'国家'),'印度尼西亚');assert.equal(get(n,'销售区域'),'东南亚');
 }
});
test('negative or paused normal-stock phrases cannot be overridden by historical stock matches',()=>{
 for(const phrase of ['不再正常备货','暂停正常备货','停止正常备货','暂不正常备货','非正常备货','正常备货已停止']) {
  const name='新品'+phrase,a=analyze([old('旧','S',{金蝶名称:name,是否正常备货:'正常备货'})],[material('新','S',name)]),n=C.resolve(a).rows.at(-1);
  assert.equal(get(n,'是否正常备货'),'');assert.equal(n.fields.是否正常备货.method,'pending');assert.match(n.fields.是否正常备货.reason,/否定|暂停/);
 }
});
test('completion placeholders and numeric classifications are blocked but numeric models and price zero remain valid',()=>{
 for(const value of ['待补全','--','—','－－','0',0,'123','1e3']) {
  const a=analyze([old('旧','S',{销售区域:value})],[material('新','S')]),r=C.resolve(a);assert.equal(r.canExport,true);assert.equal(get(r.rows.at(-1),'销售区域'),'');
  const manual=C.resolve(a,{'新':{销售区域:value}});assert.equal(manual.canExport,false);assert(manual.pendingFields.some(p=>p.field==='销售区域'));assert(C.validateResult(a,manual).some(p=>p.field==='销售区域'));
 }
 const a=analyze([old('旧','S')],[material('新','S')]);
 for(const field of ['销售产品线','品牌']){const r=C.resolve(a,{'新':{[field]:'123'}});assert.equal(r.canExport,false);assert(r.pendingFields.some(p=>p.field===field));assert(C.validateResult(a,r).some(p=>p.field===field));}
 const allowed=C.resolve(a,{'新':{型号:117,财务加权平均价:0}});assert.equal(allowed.canExport,true);assert.equal(get(allowed.rows.at(-1),'型号'),'117');assert.equal(get(allowed.rows.at(-1),'财务加权平均价'),0);
});

test('blank creation dates default to 2024 while unsupported classifications still require review',()=>{
 for(const date of ['', '   ', '\u3000']){
  const original=old('旧','S',{金蝶创建时间:'历史原日期',销售产品线:'历史人工值','上架时间（月）':'历史月龄',生命周期:'历史阶段'});
  const a=analyze([original],[material('新','NO-MATCH','陌生商品','陌生组',date)]),r=C.resolve(a),n=r.rows.at(-1);
  assert.equal(r.canExport,false);assert(r.pendingFields.length>0);assert.deepEqual(C.validateResult(a,r),[]);
  for(const field of [...C.REQUIRED_HEADERS.filter(h=>!['当前日期','上架时间（月）','生命周期'].includes(h)),'型号','品牌','国家','是否正常备货'])assert.equal(get(n,field),'',field);
  assert.equal(get(n,'金蝶创建时间'),45292);assert.equal(get(n,'上架时间（月）'),'34个月');assert.equal(get(n,'生命周期'),'衰弱期');assert(!r.pendingFields.some(p=>p.code==='新'&&p.field==='金蝶创建时间'));
  assert.equal(get(n,'当前日期'),46340);unchangedExceptDates(r.rows[0].values,original);assert.deepEqual(C.resolve(a).rows,r.rows);
  for(const field of ['上架时间（月）','生命周期']){
   const forged=structuredClone(r);forged.rows.at(-1).values[H.indexOf(field)]=field==='上架时间（月）'?'0个月':'新品期';
   assert(C.validateResult(a,forged).some(e=>e.field===field),'missing creation date must not permit fabricated '+field);
  }
 }
});
test('manual clearing preserves classification blanks and defaults the cleared creation date',()=>{
 const a=analyze([old('旧','S',{品牌:'旧品牌'})],[material('新','S')]),overrides={'新':{销售产品线:'   ',销售区域:'',品牌:'',金蝶创建时间:'  '}};
 const r=C.resolve(a,overrides),n=r.rows.at(-1);
 assert.equal(r.canExport,false);assert.deepEqual(C.validateResult(a,r),[]);
 for(const field of ['销售产品线','销售区域','品牌'])assert.equal(get(n,field),'');
 assert.equal(get(n,'金蝶创建时间'),45292);assert.equal(get(n,'上架时间（月）'),'34个月');assert.equal(get(n,'生命周期'),'衰弱期');
 assert.equal(n.fields.销售产品线.method,'manual');assert.deepEqual(C.resolve(a,overrides).rows,r.rows);
});

test('existing blank creation dates use the default in both Excel date systems without changing filled dates',()=>{
 for(const use1904 of [false,true]){
  const source=[old('空','A',{金蝶创建时间:''}),old('空格','B',{金蝶创建时间:' \u3000 '}),old('公式空','C'),old('有效','D',{金蝶创建时间:'2026/10/01'}),old('零','E',{金蝶创建时间:0}),old('异常','F',{金蝶创建时间:'-'})];
  const b=book(H,source,use1904);b.Sheets.数据.E4={t:'s',v:'',f:'IF(1,"",1)'};
  const a=C.analyze(b,null,{asOfDate:'2026-12-04'}),r=C.resolve(a),serial=45292-(use1904?1462:0);
  for(const row of r.rows.slice(0,3)){assert.equal(get(row,'金蝶创建时间'),serial);assert.equal(get(row,'上架时间（月）'),'35个月');assert.equal(get(row,'生命周期'),'衰弱期');assert(row.updatedColumns.includes(4));assert.equal(row.fields.金蝶创建时间.method,'default');assert(!r.pendingFields.some(p=>p.code===row.code));}
  assert.equal(get(r.rows[3],'金蝶创建时间'),'2026/10/01');assert.equal(get(r.rows[4],'金蝶创建时间'),0);assert.equal(get(r.rows[5],'金蝶创建时间'),'-');assert.deepEqual(C.validateResult(a,r),[]);
  const forged=structuredClone(r);forged.rows[0].values[4]=serial+1;forged.rows[0].cells[4].v=serial+1;assert(C.validateResult(a,forged).some(p=>p.field==='金蝶创建时间'));
 }
});

test('dimension alone fills only genuinely empty historical cells with original classification constraints',()=>{
 const source=[old('teacher','SHARED',{销售产品线:'甲',销售系列:'甲系列',三级分类:'甲三级',型号:'123'}),old('other','SHARED',{销售产品线:'乙',销售系列:'乙系列',三级分类:'乙三级'}),old('target','SHARED',{销售产品线:'甲',销售系列:'甲系列',三级分类:'',型号:'',品牌:'/',国家:'无',销售区域:' ',是否正常备货:0,财务加权平均价:''})];
 const a=C.analyze(book(H,source),null,{asOfDate:'2026-11-14'}),r=C.resolve(a),n=r.rows[2];
 assert.equal(r.canExport,true);assert.equal(a.counts.materialRows,0);assert.equal(get(n,'三级分类'),'甲三级');assert.equal(get(n,'型号'),'123');
 for(const [field,v]of [['品牌','/'],['国家','无'],['销售区域',' '],['是否正常备货',0],['财务加权平均价',''],['金蝶创建时间','2024/01/01']])assert.equal(get(n,field),v);
 assert(n.updatedColumns.includes(H.indexOf('三级分类')));assert(!n.updatedColumns.includes(H.indexOf('品牌')));
 const bad=structuredClone(r);bad.rows[2].values[H.indexOf('品牌')]='换品牌';bad.rows[2].cells[H.indexOf('品牌')]={t:'s',v:'换品牌'};bad.rows[2].updatedColumns.push(H.indexOf('品牌'));
 assert(C.validateResult(a,bad).some(e=>e.field==='品牌'&&e.sourceRow===4&&e.isNew===false));
});

test('duplicate original codes retain contradictory learning evidence and every occurrence',()=>{
 const a=C.analyze(book(H,[old('dup','SHARED',{三级分类:'甲'}),old('x','X'),old('dup','SHARED',{三级分类:'乙'}),old('target','SHARED',{三级分类:''})]),null,{asOfDate:'2026-11-14'}),r=C.resolve(a);
 assert.equal(r.canExport,true);assert.deepEqual(r.rows.map(x=>x.code),['dup','x','dup','target']);assert.equal(get(r.rows[3],'三级分类'),'');
 assert.deepEqual(r.rows[3].fields.三级分类.candidates.map(c=>c.value),['甲','乙']);assert.deepEqual(r.rows[3].fields.三级分类.sourceRows,[2,4]);
 const bad=structuredClone(r);[bad.rows[0],bad.rows[1]]=[bad.rows[1],bad.rows[0]];assert(C.validateResult(a,bad).length>0);
});

test('original formula blanks are not filled and original date errors are handled without fabricating ages',()=>{
 const d=book(H,[old('a','S'),old('b','S',{三级分类:'',金蝶创建时间:'11月6日'}),old('c','S',{金蝶创建时间:'2030-01-01'})]);
 d.Sheets.数据.P3={t:'s',v:'',f:'IF(1,"",1)'};d.Sheets.数据.U2={t:'e',f:'BAD()',v:23};d.Sheets.数据.V2={t:'n',f:'1+2'};
 const a=C.analyze(d,null,{asOfDate:'2026-11-14'}),r=C.resolve(a);assert.equal(r.canExport,false);assert.equal(get(r.rows[1],'三级分类'),'');assert.equal(r.rows[1].cells[15].f,'IF(1,"",1)');
 for(const row of r.rows.slice(1)){assert.equal(get(row,'上架时间（月）'),'');assert.equal(get(row,'生命周期'),'');assert(r.pendingFields.some(p=>p.sourceRow===row.sourceRow&&p.field==='金蝶创建时间'));}
 assert.equal(r.rows[0].cells[H.indexOf('当前日期')].f,'TODAY()');
 d.Sheets.数据.E2={t:'n',f:'TODAY()'};assert.equal(C.resolve(C.analyze(d,null)).canExport,false);
});

test('date formulas use compacted final row numbers and cached values, including prefixed header and source gaps',()=>{
 const d=book(H,[old('a','S'),[],old('b','S')]);d.Sheets.数据.A1={t:'s',v:'物料编码'};
 const a=C.analyze(d,null,{asOfDate:'2026-11-14'}),r=C.resolve(a),n=r.rows[1],v=n.cells[H.indexOf('上架时间（月）')];
 assert.equal(n.sourceRow,4);assert.match(v.f,/E3/);assert.doesNotMatch(v.f,/E4/);assert.match(v.f,/DATEDIF/);assert.match(v.f,/MID\(.+,5,1\)/);assert.equal(v.v,'34个月');
 for(const row of r.rows)for(const field of ['当前日期','上架时间（月）','生命周期'])assert(row.updatedColumns.includes(H.indexOf(field)));
 const bad=structuredClone(r);bad.rows[1].cells[H.indexOf('上架时间（月）')].f='1';assert(C.validateResult(a,bad).some(e=>e.field==='上架时间（月）'&&e.sourceRow===4));
});

test('classification mappings use original history only and can resolve missing taxonomy without shared SKU',()=>{
 const teacher=old('a','A',{三级分类:'售后配件'}),target=old('b','B',{三级分类:'',型号:'不同型号'});
 const a=C.analyze(book(H,[teacher,target]),null,{asOfDate:'2026-11-14'}),before=JSON.stringify(a.groups),r=C.resolve(a);
 assert.equal(get(r.rows[1],'三级分类'),'售后配件');assert.equal(r.rows[1].fields.三级分类.method,'history-classification');
 assert.equal(JSON.stringify(a.groups),before);assert.deepEqual(C.resolve(a).rows,r.rows);
});

test('old-prefixed return SKUs are recognized and cannot use a normal-state category',()=>{
 const a=C.analyze(book(H,[old('base','Z21-A',{三级分类:'普通'}),old('target','L-RE-Z21-A',{金蝶名称:'老款全新换包装Z21',三级分类:''})]),null,{asOfDate:'2026-11-14'}),r=C.resolve(a);
 assert.equal(get(r.rows[1],'三级分类'),'');assert.equal(r.canExport,true);
});

test('unresolved historical fields require row-specific confirmation and never share a review across duplicate codes',()=>{
 const source=[old('dup','A',{销售系列:'',型号:''}),old('dup','B',{销售系列:'',型号:''})];
 const a=C.analyze(book(H,source),null,{asOfDate:'2026-11-14'}),r=C.resolve(a);
 assert.equal(r.canExport,false);assert.equal(C.unconfirmedRows(r).length,2);assert.equal(r.unresolved.length,4);
 const first=C.rowKey(r.rows[0]),second=C.rowKey(r.rows[1]);assert.notEqual(first,second);
 const confirmations={[first]:C.reviewToken(r,r.rows[0])},one=C.resolve(a,{},confirmations);
 assert.equal(one.canExport,false);assert.deepEqual(C.unconfirmedRows(one).map(C.rowKey),[second]);assert(one.unresolved.every(field=>field.sourceRow===3));
 confirmations[second]=C.reviewToken(one,one.rows[1]);
 const complete=C.resolve(a,{},confirmations);assert.equal(complete.canExport,true);assert.equal(complete.pendingFields.length,4);assert.deepEqual(complete.unresolved,[]);
 confirmations[first]='changed outside';assert.equal(complete.confirmations[first],C.reviewToken(complete,complete.rows[0]));
});

test('manual resolution can fill original blanks while protecting nonblank fields, source dates and other rows',()=>{
 const source=[old('dup','A',{三级分类:'',型号:'',销售区域:''}),old('dup','B',{三级分类:'',型号:'',销售区域:''})];
 const d=book(H,source),a=C.analyze(d,null,{asOfDate:'2026-11-14'}),r=C.resolve(a),key=C.rowKey(r.rows[0]);
 const overrides={[key]:{三级分类:'手动确认分类',型号:'117',销售区域:'中国',销售系列:'不应覆盖',金蝶创建时间:'2026-11-14',结算价:999},dup:{三级分类:'不应串行'}};
 const n=C.resolve(a,overrides);assert.equal(get(n.rows[0],'三级分类'),'手动确认分类');assert.equal(get(n.rows[0],'型号'),'117');assert.equal(get(n.rows[0],'销售系列'),'系列甲');assert.equal(get(n.rows[0],'金蝶创建时间'),'2024/01/01');assert.equal(get(n.rows[0],'结算价'),'');
 assert.equal(get(n.rows[1],'三级分类'),'');assert.equal(get(n.rows[1],'型号'),'');assert(n.unresolved.every(field=>field.sourceRow===3));
 assert.deepEqual(C.validateResult(a,n),[]);assert.deepEqual(a.groups[0].rows[0].values,source[0]);
 const done=C.resolve(a,overrides,{[C.rowKey(n.rows[1])]:C.reviewToken(n,n.rows[1])});assert.equal(done.canExport,true);
});

test('editing a reviewed row revokes its token, while a next-day formula refresh retains the same review',()=>{
 const source=[old('a','A',{三级分类:'',销售区域:'',金蝶创建时间:'原日期未知'})];
 const d=book(H,source),a=C.analyze(d,null,{asOfDate:'2026-11-14'}),r=C.resolve(a),key=C.rowKey(r.rows[0]);
 const confirmations={[key]:C.reviewToken(r,r.rows[0])};
 assert.equal(C.resolve(a,{},confirmations).canExport,true);
 const changed=C.resolve(a,{[key]:{三级分类:'人工分类'}},confirmations);assert.equal(changed.canExport,false);assert.equal(C.unconfirmedRows(changed).length,1);
 const tomorrow=C.analyze(d,null,{asOfDate:'2026-11-15'}),retained=C.resolve(tomorrow,{},confirmations);assert.equal(retained.canExport,true);assert.notEqual(get(retained.rows[0],'当前日期'),get(r.rows[0],'当前日期'));
 const invalid=C.resolve(a,{[key]:{三级分类:'123'}},confirmations),reviewed=C.resolve(a,{[key]:{三级分类:'123'}},{[key]:C.reviewToken(invalid,invalid.rows[0])});assert.equal(reviewed.canExport,false);assert(C.validateResult(a,reviewed).some(field=>field.field==='三级分类'));
 assert(invalid.pendingFields.some(field=>field.field==='三级分类'&&!field.isNew));assert(invalid.unresolved.some(field=>field.field==='三级分类'));
});

test('explicit product-name states use existing scene-specific categories and preserve all maintained classifications',()=>{
 const history=[
  old('used','K1-OLD',{金蝶名称:'二手历史商品',场景分组:'九大产品线',销售产品分类:'二手商品-九大产品线'}),
  old('repack','RE-OLD',{金蝶名称:'全新换包装历史商品',场景分组:'九大产品线',销售产品分类:'全新换包装-九大产品线'}),
  old('polluted','RE-OTHER',{金蝶名称:'全新换包装旧记录',场景分组:'九大产品线',销售产品分类:'全新品'}),
  ...[['new-used','K1-TARGET','二手新商品'],['new-repack','RE-TARGET','全新换包装新商品'],['alias','RE-ALIAS','新换包装新商品'],['old-prefix','L-RE-TARGET','老款全新换包装新商品']].map(([code,sku,name])=>old(code,sku,{金蝶名称:name,场景分组:'九大产品线',销售产品分类:''}))
 ];
 const a=C.analyze(book(H,history),null,{asOfDate:'2026-11-14'}),r=C.resolve(a);
 assert.equal(get(r.rows[2],'销售产品分类'),'全新品');
 for(const row of r.rows.slice(3)){
  const expected=row.code==='new-used'?'二手商品-九大产品线':'全新换包装-九大产品线';
  assert.equal(get(row,'销售产品分类'),expected);assert.equal(row.fields.销售产品分类.method,'derived');assert.match(row.fields.销售产品分类.reason,/金蝶名称/);
  assert.deepEqual(row.fields.销售产品分类.sourceRows,row.code==='new-used'?[2]:[3]);
 }
 assert.deepEqual(a.groups.flatMap(g=>g.rows).map(row=>row.values),history);
});

test('K1 和 RE 按 SKU 独立标记及场景分类，捐赠和老款精确关联原成品',()=>{
 const used='二手商品-九大产品线',repack='全新换包装-九大产品线',scene='九大产品线';
 const history=[
  old('成品','V41-A-BK-12AH',{场景分组:scene,型号:'V41-BK-12AH',销售系列:'V41'}),
  old('其他成品','OT03-A-BK',{场景分组:'其他',销售系列:'OT03',销售产品分类:'其他/成品'}),
  old('旧二手','K1-V42',{场景分组:scene,销售产品分类:used}),
  old('旧换包装','RE-V42',{场景分组:scene,销售产品分类:repack}),
  old('其他二手','K1-O1',{场景分组:'其他',销售产品分类:'二手商品-其他/成品'}),
  old('其他换包装','RE-O1',{场景分组:'其他',销售产品分类:'全新换包装-其他/成品'}),
  old('手填','JZ-K1-V45-A-BK-12AH',{场景分组:scene,销售产品分类:'原分类',型号:'原型号'})
 ];
 const codes=['JZ-K1-V41-A-BK-12AH','L-K1-V41-A-BK-12AH','V41-K1-A-BK-12AH','RE-V41-A-BK-12AH','JZ-RE-V41-A-BK-12AH','l-re-V41-A-BK-12AH','JZ-K1-OT03-A-BK','JZ-RE-OT03-A-BK'];
 const a=analyze(history,codes.map(s=>material(s,s,'捐赠商品','产品/轮椅/退回件'))),r=C.resolve(a);
 const rows=r.rows.slice(history.length);
 assert.deepEqual(rows.map(x=>get(x,'销售产品分类')),[used,used,used,repack,repack,repack,'二手商品-其他/成品','全新换包装-其他/成品']);
 for(const row of rows.slice(0,6)){
   assert.equal(get(row,'销售系列'),'V41');assert.equal(get(row,'型号'),'V41-BK-12AH');
   assert.match(row.fields.销售产品分类.reason,/SKU/);
 }
 unchangedExceptDates(r.rows[6].values,history[6]);
 const edited=C.resolve(a,{[codes[0]]:{销售产品分类:'人工分类',型号:'手填型号'}});
 assert.equal(get(edited.rows[history.length],'销售产品分类'),'人工分类');
 assert.equal(get(edited.rows[history.length],'型号'),'手填型号');
 assert.equal(get(edited.rows[history.length+1],'销售产品分类'),used);
});
test('型号后的 RE 表示颜色，单词中的 RE 和型号 K10 不改变成色，状态冲突留待确认',()=>{
 const used='二手商品-九大产品线',repack='全新换包装-九大产品线',scene='九大产品线';
 const history=[old('普通','Z11-A-RE',{场景分组:scene,型号:'Z11-RE'}),old('二手','K1-U1',{销售产品分类:used,场景分组:scene}),old('换包装','RE-U1',{销售产品分类:repack,场景分组:scene})];
 const input=['Z11-A-RE','K1-Z11-A-RE','JZ-K1-Z11-A-RE','RE-Z11-A-RE','K10-A-RD','Z11-CareCo'].map(s=>material(s,s,'未标成色'));
 input.push(['两列冲突','JZ-K1-Z11-A-RE','RE-Z11-A-RE','捐赠商品','2026/01/01','测试组'],
   material('名称冲突','JZ-K1-Z11-A-RE','全新换包装助行器'));
 const r=C.resolve(analyze(history,input)),rows=r.rows.slice(history.length);
 assert.deepEqual(rows.map(x=>get(x,'销售产品分类')),['全新品',used,used,repack,'全新品','全新品','','']);
 for(const row of rows.slice(0,4))assert.equal(get(row,'型号'),'Z11-RE');
 for(const row of rows.slice(-2))assert.match(row.fields.销售产品分类.reason,/冲突/);
});
test('退回分类不同仍能精确关联原成品，缺少适用场景不继承历史全新品',()=>{
 const history=[old('商品','D50-RD',{场景分组:'九大产品线',销售区域:'美国',型号:'D50-RD'}),
   old('同系列','K1-D50-BL',{物料分组:'退回件',场景分组:'九大产品线',销售产品分类:'二手商品-九大产品线',三级分类:'二手商品',销售区域:'中国'}),
   old('误填','RE-Z02',{场景分组:'独立场景',销售产品分类:'全新品'})];
 const r=C.resolve(analyze(history,[material('捐赠','JZ-K1-D50-RD','捐赠代步车','退回件'),material('换包装','RE-Z02')]));
 assert.equal(get(r.rows[3],'销售产品分类'),'二手商品-九大产品线');
 assert.equal(get(r.rows[3],'销售区域'),'美国');
 assert.equal(get(r.rows[2],'销售产品分类'),'全新品');
 assert.equal(get(r.rows[4],'销售产品分类'),'');
 const existing=old('原退回','K1-D50-RD',{物料分组:'退回件',场景分组:'九大产品线',销售产品分类:'二手商品-九大产品线',三级分类:'二手商品',销售区域:''});
 const before=C.resolve(analyze([history[0],existing],[]));
 assert.equal(get(before.rows[1],'销售区域'),'');
});
test('name-based classes distinguish other finished goods from accessories and do not invent unseen categories',()=>{
 const history=[
  old('other-used','K1-OTHER',{金蝶名称:'二手马桶椅',场景分组:'其他',销售产品分类:'二手商品-其他/成品'}),
  old('other-repack','RE-OTHER',{金蝶名称:'全新换包装马桶椅',场景分组:'其他',销售产品分类:'全新换包装-其他/成品'}),
  old('part-used','K1-PART',{金蝶名称:'二手配件',销售产品线:'其他/配件',销售系列:'售后配件',场景分组:'其他',销售产品分类:'其他/配件'}),
  old('target-used','K1-NEW',{金蝶名称:'二手另系列马桶椅',销售系列:'新系列',场景分组:'其他',销售产品分类:''}),
  old('target-repack','RE-NEW',{金蝶名称:'全新换包装另系列马桶椅',销售系列:'新系列',场景分组:'其他',销售产品分类:''}),
  old('target-part','K1-NEWPART',{金蝶名称:'二手配件新品',销售产品线:'其他/配件',销售系列:'售后配件',场景分组:'其他',销售产品分类:''}),
  old('no-history','K1-NINE',{金蝶名称:'二手九大商品',销售系列:'新系列',场景分组:'九大产品线',销售产品分类:''})
 ];
 const r=C.resolve(C.analyze(book(H,history),null,{asOfDate:'2026-11-14'}));
 assert.deepEqual(r.rows.slice(3).map(row=>get(row,'销售产品分类')),['二手商品-其他/成品','全新换包装-其他/成品','其他/配件','']);
 assert(r.pendingFields.some(field=>field.code==='no-history'&&field.field==='销售产品分类'));assert.match(r.rows[6].fields.销售产品分类.reason,/没有对应场景的历史分类/);
});

test('ambiguous ordinary names and contradictory name/SKU states remain unresolved rather than defaulting to new products',()=>{
 const history=[
  old('normal','S',{金蝶名称:'普通马桶椅',场景分组:'其他',销售产品分类:'全新品'}),
  old('other','T',{金蝶名称:'普通马桶椅改款',场景分组:'其他',销售产品分类:'其他/成品'}),
  old('used','K1-OLD',{金蝶名称:'二手历史商品',场景分组:'九大产品线',销售产品分类:'二手商品-九大产品线'}),
  old('ordinary','NO-MATCH',{金蝶名称:'普通新品',场景分组:'其他',销售产品分类:''}),
  old('conflict','RE-CONFLICT',{金蝶名称:'二手但SKU冲突',场景分组:'九大产品线',销售产品分类:''})
 ];
 const r=C.resolve(C.analyze(book(H,history),null,{asOfDate:'2026-11-14'}));
 assert.equal(get(r.rows[3],'销售产品分类'),'');assert.equal(get(r.rows[4],'销售产品分类'),'');assert.match(r.rows[4].fields.销售产品分类.reason,/冲突/);
});

test('model candidates preserve PRO/color text and multiple or missing candidates still need review',()=>{
 const history=[old('base','AY08-A-PRO',{型号:'AY08-PRO'}),old('one','Z1-BL',{型号:'Z1-BL'}),old('two','Z1-BL',{型号:'Z1-BL-PRO'})];
 const r=C.resolve(analyze(history,[material('used','K1-AY08-A-PRO','二手AY08'),material('repack','RE-AY08-A-PRO','全新换包装AY08'),material('many','RE-Z1-BL','全新换包装Z1'),material('none','K1-NONE','二手未知','无历史组')]));
 for(const code of ['used','repack'])assert.equal(get(r.rows.find(row=>row.code===code),'型号'),'AY08-PRO');
 for(const code of ['many','none']){assert.equal(get(r.rows.find(row=>row.code===code),'型号'),'');assert(r.pendingFields.some(field=>field.code===code&&field.field==='型号'));}
 assert.deepEqual(r.rows.find(row=>row.code==='many').fields.型号.candidates.map(candidate=>candidate.value),['Z1-BL','Z1-BL-PRO']);
});

test('explicit accessory classifications allow blank models without exempting ordinary goods or invalid edits',()=>{
 const accessory=old('part','PART',{销售产品线:'其他/配件',销售系列:'售后配件',销售产品分类:'其他/配件',型号:''});
 const a=C.analyze(book(H,[accessory]),null,{asOfDate:'2026-11-14'}),r=C.resolve(a),key=C.rowKey(r.rows[0]);
 assert.equal(r.canExport,true);assert.equal(get(r.rows[0],'型号'),'');assert(!r.pendingFields.some(p=>p.field==='型号'));
 assert.equal(get(C.resolve(a,{[key]:{型号:'配件型号'}}).rows[0],'型号'),'配件型号');
 assert.equal(C.resolve(a,{[key]:{型号:''}}).canExport,true);
 const bad=C.resolve(a,{[key]:{型号:'待确认'}});assert.equal(bad.canExport,false);assert(bad.pendingFields.some(p=>p.field==='型号'));
 const ordinary=C.resolve(C.analyze(book(H,[old('ordinary','OTHER',{金蝶名称:'带配件的成品',型号:''})]),null,{asOfDate:'2026-11-14'}));
 assert.equal(ordinary.canExport,false);assert(ordinary.pendingFields.some(p=>p.field==='型号'));
 const original=old('kept','KEEP',{销售产品分类:'其他配件',型号:'手工型号'}),kept=C.analyze(book(H,[original]),null,{asOfDate:'2026-11-14'});
 assert.equal(get(C.resolve(kept,{[C.rowKey(C.resolve(kept).rows[0])]:{型号:''}}).rows[0],'型号'),'手工型号');
});

test('first and second categories use stable group and product-line history across series and product states',()=>{
 const history=[old('a','A',{销售系列:'系列A',一级品类:'轮椅',二级分类:'手动轮椅'}),old('b','K1-B',{销售系列:'系列B',销售产品分类:'二手商品',三级分类:'二手',一级品类:'轮椅',二级分类:'手动轮椅'}),old('target','RE-NEW',{销售系列:'新系列',销售产品分类:'全新换包装',三级分类:'自留细类',一级品类:'',二级分类:''})];
 const r=C.resolve(C.analyze(book(H,history),null,{asOfDate:'2026-11-14'})),row=r.rows[2];
 assert.equal(get(row,'一级品类'),'轮椅');assert.equal(get(row,'二级分类'),'手动轮椅');
 assert.match(row.fields.一级品类.reason,/物料分组、销售产品线/);assert.deepEqual(row.fields.一级品类.sourceRows,[2,3]);
 unchangedExceptDates(r.rows[0].values,history[0]);unchangedExceptDates(r.rows[1].values,history[1]);
 for(const field of ['销售系列','销售产品分类','三级分类'])assert.equal(get(row,field),history[2][H.indexOf(field)]);
});

test('category candidates honor existing hierarchy, scene and product line and never vote on conflicts',()=>{
 const history=[old('a','A',{一级品类:'轮椅',二级分类:'手动轮椅'}),old('b','B',{一级品类:'轮椅',二级分类:'电动轮椅'}),old('c','C',{一级品类:'轮椅',二级分类:'手动轮椅'}),old('target','NEW',{一级品类:'',二级分类:''})];
 let r=C.resolve(C.analyze(book(H,history),null,{asOfDate:'2026-11-14'})),row=r.rows.at(-1);
 assert.equal(get(row,'一级品类'),'轮椅');assert.equal(get(row,'二级分类'),'');assert.deepEqual(row.fields.二级分类.candidates.map(c=>c.value),['手动轮椅','电动轮椅']);
 for(const changed of [{一级品类:'原人工品类',二级分类:''},{场景分组:'其他场景',一级品类:'',二级分类:''},{销售产品线:'其他线',一级品类:'',二级分类:''}]) {
  r=C.resolve(C.analyze(book(H,[history[0],old('target','NEW',changed)]),null,{asOfDate:'2026-11-14'}));row=r.rows.at(-1);
  assert.equal(get(row,'二级分类'),'');assert.equal(get(row,'一级品类'),changed.一级品类);
 }
});

test('category fallback requires unique history and new fills cannot become evidence for other rows',()=>{
 const history=[old('a','A',{物料分组:'原组',销售系列:'原系列',一级品类:'轮椅',二级分类:'手动轮椅'}),old('target','NEW',{物料分组:'新组',销售系列:'新系列',一级品类:'',二级分类:''}),old('unknown','UNKNOWN',{物料分组:'新组',销售产品线:'',销售系列:'',场景分组:'',销售产品分类:'独立商品',三级分类:'',一级品类:'',二级分类:''})];
 const r=C.resolve(C.analyze(book(H,history),null,{asOfDate:'2026-11-14'}));
 assert.equal(get(r.rows[1],'一级品类'),'轮椅');assert.equal(get(r.rows[1],'二级分类'),'手动轮椅');assert.match(r.rows[1].fields.一级品类.reason,/销售产品线的唯一品类/);
 assert.equal(get(r.rows[2],'一级品类'),'');assert.equal(get(r.rows[2],'二级分类'),'');
});

test('an exact original SKU outranks broad base-model conflicts for returned product categories',()=>{
 const source=old('base','U31-E-GY-X',{金蝶名称:'原商品',一级品类:'轮椅',二级分类:'手动轮椅',三级分类:'手动轮椅'});
 const other=old('other','RE-U31-OG',{金蝶名称:'全新换包装另一商品',物料分组:'退回组',一级品类:'配件',二级分类:'售后配件',三级分类:''});
 const targets=['RE','K1'].map(state=>old(state,state+'-U31-E-GY-X',{金蝶名称:state==='RE'?'全新换包装原商品':'二手原商品',物料分组:'退回组',销售产品分类:state,三级分类:'二手商品',一级品类:'',二级分类:''}));
 const r=C.resolve(C.analyze(book(H,[source,other,...targets]),null,{asOfDate:'2026-11-14'}));
 for(const row of r.rows.slice(2)){
  assert.equal(get(row,'一级品类'),'轮椅');assert.equal(get(row,'二级分类'),'手动轮椅');
  assert.equal(row.fields.一级品类.method,'history-base-sku-category');assert.deepEqual(row.fields.一级品类.sourceRows,[2]);
 }
});
