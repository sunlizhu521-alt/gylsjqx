const test=require('node:test'),assert=require('node:assert/strict');
const X=require('../vendor/xlsx.full.min.js'),C=require('../fulfillment-core.js'),D=require('../fulfillment-dimensions.js');
const book=(headers,rows)=>({SheetNames:['维度'],Sheets:{维度:X.utils.aoa_to_sheet([headers,...rows])}});
const roster=rows=>D.parse(book(['姓名','一级部门'],rows),'roster','花名册.xlsx');
const channels=rows=>D.parse(book(['运营','销售分渠道','事业部'],rows.map(([name,value])=>[name,value,'海外事业一部'])),'channels','渠道.xlsx');
const source=(name,extra={})=>({rows:[C.COLUMNS.map(key=>({t:C.QUANTITY_FIELDS.includes(key)?'n':'s',v:({'运营':name,'事业部':'原事业部','销售分渠道':'原渠道','物料编码':'001','未交付数量':0,'下单月份':'2026年11月',...extra})[key]??''}))],sources:[{sheet:'徐英',row:8}],counts:[],warnings:[]});
const val=(result,key)=>result.rows[0][C.COLUMNS.indexOf(key)].v;

test('一级部门驱动事业部及非海外一渠道；归属转换不修改来源、数量、零值',()=>{
 const input=source('员工甲'),before=structuredClone(input),output=D.apply(input,{roster:roster([['员工甲','国内事业部']]),channels:channels([['员工甲','海外事业一部*旧渠道']])});
 assert.equal(val(output,'事业部'),'国内事业部');assert.equal(val(output,'销售分渠道'),'国内事业部');assert.equal(val(output,'未交付数量'),0);assert.deepEqual(input,before);
 assert.equal(output.dimensionReview.length,2);assert.match(output.dimensionReview[0].需要处理,/花名册.xlsx.*第 2 行/);
});
test('海外一渠道按完整运营精确关联；重复的一致映射可用',()=>{
 const input=source('员工甲'),r=roster([['员工甲','海外事业一部'],['员工甲','海外事业一部']]),c=channels([['员工甲','海外事业一部*渠道A'],['员工甲','海外事业一部*渠道A'],['员工甲乙','海外事业一部*渠道B']]);
 const output=D.apply(input,{roster:r,channels:c});assert.equal(val(output,'销售分渠道'),'海外事业一部*渠道A');
 assert.equal(val(D.apply(source('员工甲+员工乙'),{roster:r,channels:c}),'事业部'),'原事业部');
});
test('未匹配姓名或没有一级部门按已离职保留两项原值；空运营不误判离职',()=>{
 for(const rows of [[['其他人','国内事业部']],[['员工甲','']],[['员工甲','/']]]){
  const output=D.apply(source('员工甲'),{roster:roster(rows),channels:channels([['员工甲','海外事业一部*渠道A']])});
  assert.equal(val(output,'事业部'),'原事业部');assert.equal(val(output,'销售分渠道'),'原渠道');assert.match(output.dimensionReview[0].结果,/已离职/);
 }
 const output=D.apply(source(' '),{roster:roster([['员工甲','国内事业部']])});assert.equal(output.dimensionReview[0].结果,'需核对');assert.doesNotMatch(output.dimensionReview[0].需要处理,/已离职/);
});
test('多部门、多个渠道、部分空映射必须保留原值并给出候选来源',()=>{
 for(const entries of [[['员工甲','国内事业部/海外事业一部']],[['员工甲','国内事业部'],['员工甲','海外事业一部']],[['员工甲','国内事业部'],['员工甲','']]]){
  const output=D.apply(source('员工甲'),{roster:roster(entries)});assert.equal(val(output,'事业部'),'原事业部');assert.equal(output.dimensionReview[0].结果,'需核对');assert.match(output.dimensionReview[0].建议值,/国内事业部/);
 }
 for(const entries of [[['员工甲','渠道A'],['员工甲','渠道B']],[['员工甲','渠道A'],['员工甲','']],[['其他人','渠道A']]]){
  const output=D.apply(source('员工甲'),{roster:roster([['员工甲','海外事业一部']]),channels:channels(entries)});assert.equal(val(output,'事业部'),'海外事业一部');assert.equal(val(output,'销售分渠道'),'原渠道');assert.match(output.dimensionReview.at(-1).需要处理,/渠道.xlsx/);assert.equal(output.dimensionReview.at(-1).结果,'需核对');
 }
});
test('可先上传任一槽位；无维度时沿用原行为；清除或替换从原始结果重算',()=>{
 const input=source('员工甲',{'事业部':'海外事业一部'});assert.equal(D.apply(input),input);
 const c=channels([['员工甲','渠道A']]);assert.equal(val(D.apply(input,{channels:c}),'销售分渠道'),'渠道A');
 const output=D.apply(input,{roster:roster([['员工甲','海外事业一部']])});assert.equal(val(output,'销售分渠道'),'原渠道');assert.match(output.dimensionReview[0].需要处理,/请上传/);
 assert.equal(val(D.apply(input,{roster:roster([['员工甲','全球招商部']]),channels:c}),'销售分渠道'),'全球招商部');assert.equal(val(D.apply(input),'销售分渠道'),'原渠道');
});
test('两期统一映射不会产生纯归属变更差异；下载包含更新依据且数值为整数格式且保留精度',()=>{
 const previous=source('倪芷涵',{'事业部':'旧部门','未交付数量':10}),current=source('倪芷涵',{'事业部':'另一旧部门','未交付数量':12});
 const maps={roster:roster([['倪芷涵','海外事业一部']]),channels:channels([['倪芷涵','新渠道']])};
 const output=D.apply(current,maps),prior=D.apply(previous,maps);output.seriesComparison=C.seriesComparison(prior,output);assert.equal(output.seriesComparison.length,1);assert.equal(output.seriesComparison[0][7].v,2);
 output.review=C.reviewRows(output,{checks:[],issues:[]});assert.equal(output.review.filter(row=>row[12].v==='需核对').length,0,'不再应用旧硬编码渠道');
 const exported=X.read(X.write(C.workbook(output),{type:'buffer',bookType:'xlsx'}),{type:'buffer',cellNF:true});
 assert.equal(exported.Sheets.汇总表.B2.v,'海外事业一部');assert.equal(exported.Sheets.汇总表.C2.v,'新渠道');assert.equal(exported.Sheets.汇总表.N2.v,12);assert.equal(exported.Sheets.汇总表.N2.z,'0');assert.equal(exported.Sheets.系列对比.H2.v,2);assert.equal(exported.Sheets.合并核对.M2.v,'已更新');
});
test('表头缺失、重复、公式错误和空文件显式报错；公式保存结果和超大空白范围可正常读取',()=>{
 assert.throws(()=>D.parse(book(['姓名'],[['员工甲']]),'roster'),/表头/);
 assert.throws(()=>D.parse(book(['姓名','一级部门','一级部门'],[['员工甲','国内事业部','国内事业部']]),'roster'),/重复列/);
 assert.throws(()=>D.parse(book(['姓名','一级部门'],[]),'roster'),/没有有效/);
 const b=book(['姓名','一级部门'],[['员工甲','国内事业部']]);b.Sheets.维度.B2={t:'e',v:7};assert.throws(()=>D.parse(b,'roster'),/公式结果/);
 b.Sheets.维度.B2={t:'s',f:'A1',v:'国内事业部'};b.Sheets.维度['!ref']='A1:XFD1048576';assert.equal(D.parse(b,'roster').byName.get('员工甲')[0].values[0],'国内事业部');
 delete b.Sheets.维度.B2.v;assert.throws(()=>D.parse(b,'roster'),/公式结果/);
});
