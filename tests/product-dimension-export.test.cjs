const test = require('node:test');
const assert = require('node:assert/strict');
const X = require('../vendor/xlsx.full.min.js');
const Zip = require('../vendor/jszip.min.js');
const Core = require('../product-dimension-core.js');
const Export = require('../product-dimension-export.js');
const D = ['物料编码','领星SKU','SKU','金蝶名称','金蝶创建时间','物料分组','销售产品线','销售系列','销售产品分类','财务加权平均价','不含税结算价','结算价','场景分组','一级品类','二级分类','三级分类','型号','品牌','国家','销售区域','当前日期','上架时间（月）','生命周期','是否正常备货'];
const M = ['编码','领星SKU','SKU','名称','创建日期','物料分组'];
const MANUAL = {'销售产品线':'手动轮椅','销售系列':'1系列','销售产品分类':'全新品','场景分组':'九大产品线','一级品类':'轮椅','二级分类':'轮椅','三级分类':'手动轮椅','型号':'U1','销售区域':'中国'};
const MIME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const MAIN='xl/worksheets/sheet1.xml';
function confirmedResolve(analysis,overrides={}) {
  const result=Core.resolve(analysis,overrides),confirmations=Object.fromEntries(Core.unconfirmedRows(result).map(row=>[Core.rowKey(row),Core.reviewToken(result,row)]));
  return Core.resolve(analysis,overrides,confirmations);
}
function makeBook(headers,rows,name='维度原表') {
  const book=X.utils.book_new();X.utils.book_append_sheet(book,X.utils.aoa_to_sheet([headers,...rows]),name);return book;
}
async function fixture() {
  const book=makeBook(D,[[' 001 ','保留SKU',0,'原商品','原日期','原分组',2],['001','','','重复行','','',99],['002','','','人工商品','','','手工填写'],[0,'0',0,'零编码','','','文字缓存']]);
  const sheet=book.Sheets.维度原表;
  sheet.G2={t:'n',v:2,f:'1+1'};sheet.G5={t:'s',v:'文字缓存',f:'"文字缓存"'};
  sheet.U2={t:'n',v:46331,f:'TODAY()',z:'yyyy/mm/dd'};sheet.V2={t:'s',v:'人工月龄'};sheet.W2={t:'s',v:'人工阶段'};
  sheet.G1.c=[{a:'作者',t:'保留表头批注'}];sheet.G3.c=[{a:'作者',t:'保留重复行批注'}];sheet.G4.c=[{a:'作者',t:'保留原第四行批注'}];
  sheet.D3.l={Target:'https://example.com/duplicate'};sheet.D4.l={Target:'https://example.com/kept'};
  sheet['!rows']=[{}, {hidden:true}, {hidden:true}, {hidden:true}];sheet['!cols']=[{wch:22},{hidden:true}];sheet['!autofilter']={ref:'A1:X5'};
  const aux=X.utils.aoa_to_sheet([['辅助原表',2]]);aux.B1.f='1+1';aux.A1.c=[{a:'人工',t:'辅助不变'}];X.utils.book_append_sheet(book,aux,'辅助原表');
  const zip=await Zip.loadAsync(X.write(book,{type:'buffer',bookType:'xlsx'}));
  let xml=await zip.file(MAIN).async('string');
  xml=xml.replace(/<autoFilter[^>]*\/>/,'<autoFilter ref="A1:X5"><filterColumn colId="0"><filters><filter val="001"/></filters></filterColumn></autoFilter><conditionalFormatting sqref="A2:A5"><cfRule type="duplicateValues" priority="1"/></conditionalFormatting>');
  xml=xml.replace('<f>1+1</f>','<f t="shared" si="0" ref="G2:G3">1+1</f>');
  xml=xml.replace(/(<c r="G3"[^>]*>)/,'$1<f t="shared" si="0"/>');
  zip.file(MAIN,xml);zip.file('custom/keep.bin',new Uint8Array([0,255,1,99]));
  const source=await zip.generateAsync({type:'uint8array'});
  const material=makeBook(M,[['001','不得覆盖',10,'新名称','新日期','新分组'],['0003',0,'0000','新增名称',46340,'新增分组']],'物料');material.Sheets.物料.E3.z='yyyy-mm-dd';
  const analysis=Core.analyze(X.read(source,{cellNF:true,cellStyles:true,cellDates:false}),material,{asOfDate:'2026-11-14'}),result=confirmedResolve(analysis,{'0003':MANUAL});
  assert.equal(result.canExport,true);return {source,analysis,result};
}
async function patch(source,path,fn) {
  const zip=await Zip.loadAsync(source);zip.file(path,fn(await zip.file(path).async('string')));return zip.generateAsync({type:'uint8array'});
}
function xmlCell(xml,address) {return xml.match(new RegExp('<c\\b[^>]*\\br="'+address+'"[^>]*(?:/>|>[\\s\\S]*?</c>)'))?.[0];}

test('blank creation dates export as native default dates with original styles and comments preserved',async()=>{
 for(const date1904 of [false,true]){
  const original={物料编码:'空日期',金蝶名称:'轮椅售后配件',物料分组:'轮椅售后包'},rows=[original,{...original,物料编码:'公式空日期'},{...original,物料编码:'有效日期',金蝶创建时间:'2026/10/01'}];
  const book=makeBook(D,rows.map(row=>D.map(h=>row[h]??'')));book.Workbook={WBProps:{date1904}};
  book.Sheets.维度原表.E2={t:'s',v:'  ',z:'@',c:[{a:'原作者',t:'创建时间原批注'}]};book.Sheets.维度原表.E3={t:'s',v:'',f:'IF(1,"",1)'};
  const source=X.write(book,{type:'buffer',bookType:'xlsx'}),material=makeBook(M,[['新增','','','护理床售后配件','','护理床子零件']]),analysis=Core.analyze(book,material,{asOfDate:'2026-12-04'}),result=Core.resolve(analysis);
  assert.equal(result.canExport,true);const output=X.read(await Export(source,analysis,result),{cellNF:true}).Sheets.维度原表;
  for(const row of [2,3,5]){assert.equal(output['E'+row].v,45292-(date1904?1462:0));assert.equal(output['E'+row].t,'n');assert.equal(output['E'+row].z,'yyyy-mm-dd');assert.equal(output['E'+row].f,undefined);assert.equal(output['V'+row].v,'35个月');assert.equal(output['W'+row].v,'衰弱期');}
  assert.equal(output.E2.c[0].t,'创建时间原批注');assert.equal(output.E4.v,'2026/10/01');
  const forged=structuredClone(result);forged.rows[0].values[4]=45293;forged.rows[0].cells[4].v=45293;await assert.rejects(()=>Export(source,analysis,forged),/创建时间|创建日期/);
 }
});

test('auto-classified after-sales parts export without row confirmations and keep original content',async()=>{
 const original={物料编码:'原配件',金蝶名称:'轮椅坐垫',金蝶创建时间:'2026-10-01',物料分组:'轮椅售后包',销售产品线:'其他/配件',销售系列:'售后配件',销售产品分类:'其他/配件',财务加权平均价:0};
 const book=makeBook(D,[D.map(h=>original[h]??'')]);book.Sheets.维度原表.N2={t:'s',v:'',c:[{a:'人工',t:'空白格原批注'}]};
 const source=X.write(book,{type:'buffer',bookType:'xlsx'}),materials=makeBook(M,[['新配件','','','护理床售后配件','2026-10-02','护理床子零件']]);
 const analysis=Core.analyze(book,materials,{asOfDate:'2026-11-14'}),result=Core.resolve(analysis);assert.equal(result.canExport,true);assert.deepEqual(result.confirmations,{});
 const output=X.read(await Export(source,analysis,result),{cellNF:true}).Sheets.维度原表;
 assert.equal(output.G2.v,'其他/配件');assert.equal(output.H2.v,'售后配件');assert.equal(output.N2.v,'配件');assert.equal(output.O2.v,'轮椅车配件');assert.equal(output.N2.c[0].t,'空白格原批注');assert.equal(output.J2.v,0);assert.equal(output.E2.v,'2026-10-01');
 assert.equal(output.H3.v,'售后配件');assert.equal(output.O3.v,'护理床配件');assert.equal(output.Q3?.v??'','');assert.equal(output.U3.f,'TODAY()');
});

test('preserves all original records, values, notes and workbook parts while replacing date formulas',async()=>{
  const {source,analysis,result}=await fixture(),bytes=await Export(source,analysis,result);
  const before=await Zip.loadAsync(source),after=await Zip.loadAsync(bytes),book=X.read(bytes,{cellNF:true,cellStyles:true}),sheet=book.Sheets.维度原表,xml=await after.file(MAIN).async('string');
  assert.deepEqual(book.SheetNames,['维度原表','辅助原表']);
  assert.deepEqual([2,3,4,5,6].map(row=>sheet['A'+row].v),['001','001','002','0','0003']);
  assert([2,3,4,5,6].every(row=>sheet['A'+row].t==='s'));
  assert.deepEqual([sheet.G2.v,sheet.G3.v,sheet.G4.v,sheet.G5.v],[2,99,'手工填写','文字缓存']);
  assert.equal(sheet.B2.v,'保留SKU');assert.equal(sheet.C2.v,0);assert.equal(sheet.E2.v,'原日期');
  assert.equal(sheet.G6.v,'手动轮椅');assert.equal(sheet.B6.v,'0');assert.equal(sheet.C6.v,'0000');assert.equal(sheet.E6.v,46340);assert.equal(sheet.E6.t,'n');assert.equal(sheet.E6.z,'yyyy-mm-dd');
  for(const row of [2,3,4,5,6]){assert.equal(sheet['U'+row].f,'TODAY()');assert.equal(sheet['U'+row].v,46340);assert.equal(sheet['U'+row].z,'yyyy-mm-dd');assert(sheet['V'+row].f);assert(sheet['W'+row].f);}
  assert.equal(sheet.V2.v,'');assert.equal(sheet.W2.v,'');assert.equal(sheet.V6.v,'0个月');assert.equal(sheet.V6.t,'s');assert.equal(sheet.W6.v,'新品期');
  assert.equal(sheet.G2.f,undefined);assert.equal(sheet.G3.f,undefined);assert.equal(sheet.G5.f,undefined);
  assert(!/<row\b[^>]*hidden=/.test(xml));assert.match(xml,/<col\b[^>]*hidden="(?:1|true)"/);assert.match(xml,/<autoFilter ref="A1:X6"\/>/);assert(!xml.includes('<filterColumn'));
  assert.match(xml,/<conditionalFormatting sqref="A2:A5">/);
  assert.equal(sheet.G1.c[0].t,'保留表头批注');assert.equal(sheet.G3.c[0].t,'保留重复行批注');assert.equal(sheet.G4.c[0].t,'保留原第四行批注');
  assert.equal(sheet.D3.l.Target,'https://example.com/duplicate');assert.equal(sheet.D4.l.Target,'https://example.com/kept');
  const workbook=await after.file('xl/workbook.xml').async('string');assert.match(workbook,/<calcPr[^>]*calcMode="auto"/);assert.match(workbook,/fullCalcOnLoad="1"/);
  for(const name of Object.keys(before.files).filter(name=>!before.files[name].dir)){
    if([MAIN,'xl/styles.xml','xl/workbook.xml'].includes(name))continue;
    assert(after.file(name),name);assert.deepEqual(await after.file(name).async('uint8array'),await before.file(name).async('uint8array'),name+' must remain unchanged');
  }
  const oldStyles=await before.file('xl/styles.xml').async('string'),newStyles=await after.file('xl/styles.xml').async('string');
  for(const name of ['fonts','fills','borders','cellXfs']){const re=new RegExp('<'+name+'[^>]*>([\\s\\S]*?)</'+name+'>');assert(newStyles.match(re)[1].startsWith(oldStyles.match(re)[1]),name+' preserves original entries');}
  const xfs=newStyles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*>/g);
  const borders=newStyles.match(/<borders\b[^>]*>([\s\S]*?)<\/borders>/)[1].match(/<border\b[^>]*?(?:\/>|>[\s\S]*?<\/border>)/g);
  for(let r=0;r<6;r++)for(let c=0;c<D.length;c++){
    const address=X.utils.encode_cell({r,c}),style=xfs[Number(xmlCell(xml,address).match(/\bs="(\d+)"/)[1])];
    const border=borders[Number(style.match(/\bborderId="(\d+)"/)[1])];
    for(const edge of ['left','right','top','bottom'])assert.ok(border.includes(`<${edge} style="thin"`),address);
  }
  assert.equal(book.Sheets.辅助原表.B1.f,'1+1');
});

test('patches only original blank cells and date columns, retaining each original cell style and comment',async()=>{
  const record=(code)=>D.map(h=>({物料编码:code,领星SKU:'U1-A',SKU:'U1-A',金蝶名称:'相同商品',金蝶创建时间:'2026/10/14',物料分组:'轮椅组',...MANUAL}[h]??''));
  const original=record('A'),target=record('B');target[D.indexOf('三级分类')]='';target[D.indexOf('品牌')]='/';target[D.indexOf('财务加权平均价')]=0;
  const book=makeBook(D,[original,target]),sheet=book.Sheets.维度原表;
  sheet.P3={t:'s',v:'',z:'@',c:[{a:'人工',t:'保留空白格批注'}]};sheet.V3={t:'s',v:'旧月龄',z:'@'};
  const source=X.write(book,{type:'buffer',bookType:'xlsx'}),analysis=Core.analyze(book,null,{asOfDate:'2026-11-14'}),result=confirmedResolve(analysis);
  assert.equal(result.rows[1].values[D.indexOf('三级分类')],'手动轮椅');
  const bytes=await Export(source,analysis,result),output=X.read(bytes,{cellNF:true}).Sheets.维度原表;
  assert.equal(output.P3.v,'手动轮椅');assert.equal(output.P3.c[0].t,'保留空白格批注');assert.equal(output.J3.v,0);assert.equal(output.R3.v,'/');assert.equal(output.E3.v,'2026/10/14');
  assert.equal(output.V3.v,'1个月');assert.equal(output.W3.v,'新品期');
  const before=await Zip.loadAsync(source),after=await Zip.loadAsync(bytes),old=await before.file(MAIN).async('string'),next=await after.file(MAIN).async('string');
  const withoutStyle=cell=>cell.replace(/\s+s="\d+"/,'');
  for(const address of ['E3','R3','J3'])assert.equal(withoutStyle(xmlCell(next,address)),withoutStyle(xmlCell(old,address)));
  const formats=async zip=>(await zip.file('xl/styles.xml').async('string')).match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g);
  const baseStyle=(xfs,cell)=>xfs[Number(cell.match(/\bs="(\d+)"/)?.[1]||0)].replace(/\s+(?:borderId|applyBorder)="\d+"/g,'');
  assert.equal(baseStyle(await formats(after),xmlCell(next,'P3')),baseStyle(await formats(before),xmlCell(old,'P3')));
  assert.match(xmlCell(next,'V3'),/t="str"/);assert.match(xmlCell(next,'V3'),/<f>/);assert.match(xmlCell(next,'V3'),/<v>1个月<\/v>/);
});

test('formula validation still rejects invalid non-date caches and permits rebuilding date caches',async()=>{
  const {source,analysis,result}=await fixture();
  for(const replacement of ['<c r="G2" t="str"><f>""</f></c>','<c r="G2"><f>1+1</f></c>','<c r="G2" t="e"><f>1/0</f><v>#DIV/0!</v></c>','<c r="G2"><f>1+1</f><v>NaN</v></c>']){
    const input=await patch(source,MAIN,xml=>xml.replace(/<c r="G2"[^>]*>[\s\S]*?<\/c>/,replacement));
    await assert.rejects(()=>Export(input,analysis,result),/G2.*缺少有效的已保存结果/);
  }
  const input=await patch(source,MAIN,xml=>xml.replace(/<c r="U2"[^>]*>[\s\S]*?<\/c>/,'<c r="U2" t="e"><f>OLD()</f><v>#NAME?</v></c>'));
  const output=X.read(await Export(input,analysis,result)).Sheets.维度原表;
  assert.equal(output.U2.f,'TODAY()');assert.equal(output.U2.v,46340);
});

test('zero, boolean false and empty text formula caches stay values outside rebuilt date columns',async()=>{
  const {source,analysis,result}=await fixture();
  const input=await patch(source,MAIN,xml=>xml.replace(/<c r="G2"[^>]*>[\s\S]*?<\/c>/,'<c r="G2"><f>0</f><v>0</v></c>').replace(/<c r="G5"[^>]*>[\s\S]*?<\/c>/,'<c r="G5" t="b"><f>FALSE()</f><v>0</v></c>'));
  const output=X.read(await Export(input,analysis,result));assert.equal(output.Sheets.维度原表.G2.v,0);assert.equal(output.Sheets.维度原表.G5.v,false);
  const empty=await patch(source,MAIN,xml=>xml.replace(/<c r="G2"[^>]*>[\s\S]*?<\/c>/,'<c r="G2" t="str"><f>""</f><v/></c>'));
  const zip=await Zip.loadAsync(await Export(empty,analysis,result));assert.match(await zip.file(MAIN).async('string'),/<c r="G2" t="inlineStr" s="\d+"><is><t xml:space="preserve"><\/t><\/is><\/c>/);
});

test('unsupported main-sheet structures fail clearly; unchanged row references remain valid',async()=>{
  const {source,analysis,result}=await fixture();
  for(const [insert,message] of [['<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>',/mergeCells/],['<tableParts count="1"><tablePart r:id="table"/></tableParts>',/tableParts/]]){
    const input=await patch(source,MAIN,xml=>xml.replace('</worksheet>',insert+'</worksheet>'));await assert.rejects(()=>Export(input,analysis,result),message);
  }
  const array=await patch(source,MAIN,xml=>xml.replace(/<f t="shared" si="0" ref="G2:G3">1\+1<\/f>/,'<f t="array" ref="G2:G3">1+1</f>'));
  await assert.rejects(()=>Export(array,analysis,result),/数组或数据表公式/);
  const formulaCF='<conditionalFormatting sqref="G2:G5"><cfRule type="expression" priority="9"><formula>G2&gt;0</formula></cfRule></conditionalFormatting>';
  const sameRows=await patch(source,MAIN,xml=>xml.replace('</worksheet>',formulaCF+'</worksheet>'));
  const output=await Zip.loadAsync(await Export(sameRows,analysis,result));assert((await output.file(MAIN).async('string')).includes(formulaCF));
  const cross=await patch(source,'xl/worksheets/sheet2.xml',xml=>xml.replace('<f>1+1</f>',"<f>'维度原表'!G4</f>"));
  const crossOutput=await Zip.loadAsync(await Export(cross,analysis,result));assert((await crossOutput.file('xl/worksheets/sheet2.xml').async('string')).includes("<f>'维度原表'!G4</f>"));
});

test('updates filter range, preserves auxiliary calculation chain and requests date recalculation',async()=>{
  const {source,analysis,result}=await fixture(),zip=await Zip.loadAsync(source);
  zip.file('xl/calcChain.xml','<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="G2" i="1"/><c r="G5"/><c r="B1" i="2"/></calcChain>');
  zip.file('xl/_rels/workbook.xml.rels',(await zip.file('xl/_rels/workbook.xml.rels').async('string')).replace('</Relationships>',`<Relationship Id="rIdCalcChain" Type="${MIME}calcChain" Target="calcChain.xml"/></Relationships>`));
  zip.file('[Content_Types].xml',(await zip.file('[Content_Types].xml').async('string')).replace('</Types>','<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'));
  const output=await Zip.loadAsync(await Export(await zip.generateAsync({type:'uint8array'}),analysis,result)),chain=await output.file('xl/calcChain.xml').async('string');
  assert.match(chain,/<c r="B1" i="2"\/>/);assert(!chain.includes('G2'));assert(!chain.includes('G5'));
  const workbook=await output.file('xl/workbook.xml').async('string');assert(workbook.includes('&apos;维度原表&apos;!$A$1:$X$6'));assert.match(workbook,/forceFullCalc="1"/);
});

test('rejects duplicate source rows, invalid source order and forged authorized updates',async()=>{
  const {source,analysis,result}=await fixture();
  await assert.rejects(()=>Export(source,analysis,{...result,canExport:false}),/待处理错误/);
  await assert.rejects(()=>Export(source,analysis,{...result,rows:[result.rows[0],result.rows[0],...result.rows.slice(2)]}),/校验|重复|顺序/);
  await assert.rejects(()=>Export(source,analysis,{...result,rows:[result.rows[1],result.rows[0],...result.rows.slice(2)]}),/校验|顺序/);
  for(const field of ['金蝶名称','销售产品线']){
    const forged=structuredClone(result),row=forged.rows[0],col=D.indexOf(field);row.values[col]='覆盖';row.cells[col]={t:'s',v:'覆盖'};row.updatedColumns.push(col);
    await assert.rejects(()=>Export(source,analysis,forged),/校验未通过/);
  }
});

test('derived formula and cache tampering is rejected at download',async()=>{
  const {source,analysis,result}=await fixture();
  for(const [field,value] of [['当前日期',46341],['上架时间（月）','100个月'],['生命周期','衰弱期']]){
    const tampered=structuredClone(result),row=tampered.rows.at(-1),col=D.indexOf(field);row.values[col]=value;row.cells[col]={...row.cells[col],v:value};
    await assert.rejects(()=>Export(source,analysis,tampered),/校验未通过/,field);
  }
  const invalid=structuredClone(result);invalid.rows[0].cells[D.indexOf('当前日期')].f='1+1';
  await assert.rejects(()=>Export(source,analysis,invalid),/校验未通过/);
  const corrected=confirmedResolve(analysis,{'0003':{...MANUAL,'金蝶创建时间':'2026-10-14'}});
  const sheet=X.read(await Export(source,analysis,corrected),{cellNF:true}).Sheets.维度原表;
  assert.equal(sheet.E6.t,'n');assert.equal(sheet.E6.v,46309);assert.equal(sheet.V6.v,'1个月');assert.equal(sheet.W6.v,'新品期');
});

test('blank prices stay blank, cleared creation date defaults, and numeric precision is preserved',async()=>{
  const {source,analysis}=await fixture();
  const blank=confirmedResolve(analysis,{'0003':{金蝶创建时间:''}});assert.equal(blank.canExport,true);
  let sheet=X.read(await Export(source,analysis,blank)).Sheets.维度原表;
  for(const col of ['J','K','L'])assert.equal(sheet[col+'6']?.v??'','');
  assert.equal(sheet.E6.v,45292);assert.equal(sheet.V6.v,'34个月');assert.equal(sheet.W6.v,'衰弱期');
  assert.match(sheet.V6.f,/IFERROR/);assert.match(sheet.W6.f,/IFERROR/);
  const prices=confirmedResolve(analysis,{'0003':{...MANUAL,'财务加权平均价':'0','不含税结算价':12.345,'结算价':'0'}});assert.equal(prices.canExport,true);
  sheet=X.read(await Export(source,analysis,prices),{cellNF:true}).Sheets.维度原表;
  for(const [col,value] of [['J',0],['K',12.345],['L',0]]){assert.equal(sheet[col+'6'].t,'n');assert.equal(sheet[col+'6'].v,value);assert.equal(sheet[col+'6'].z,'0.00');}
  const invalid=structuredClone(prices);invalid.rows.at(-1).values[D.indexOf('结算价')]=Infinity;
  await assert.rejects(()=>Export(source,analysis,invalid),/校验未通过/);
});

test('automatic SKU conflicts export blank without changing history',async()=>{
  const history=(code,line)=>D.map(h=>({物料编码:code,领星SKU:'SHARED',SKU:'SHARED',金蝶名称:code,金蝶创建时间:'2026-01-01',物料分组:'共享组',...MANUAL,销售产品线:line}[h]??''));
  const dimension=makeBook(D,[history('A','候选甲'),history('B','候选乙')]),source=X.write(dimension,{type:'buffer',bookType:'xlsx'});
  const material=makeBook(M,[['NEW','SHARED','SHARED','新增','2026-01-01','共享组']],'物料');
  const analysis=Core.analyze(dimension,material,{asOfDate:'2026-11-14'}),result=confirmedResolve(analysis);
  assert.equal(result.canExport,true);
  const sheet=X.read(await Export(source,analysis,result)).Sheets.维度原表;
  assert.equal(sheet.G4?.v??'','');assert.equal(sheet.G2.v,'候选甲');assert.equal(sheet.G3.v,'候选乙');assert.equal(sheet.A4.v,'NEW');
});

test('new material non-date source formulas export their valid saved values',async()=>{
  const {source}=await fixture(),dimension=X.read(source,{cellNF:true}),material=makeBook(M,[['NEW','','U1','缓存商品',46340,'缓存分组']],'物料');
  material.Sheets.物料.D2.f='"缓存商品"';material.Sheets.物料.F2.f='"缓存分组"';
  const analysis=Core.analyze(dimension,material,{asOfDate:'2026-11-14'}),result=confirmedResolve(analysis,{'NEW':MANUAL});
  const sheet=X.read(await Export(source,analysis,result)).Sheets.维度原表;
  assert.equal(sheet.D6.v,'缓存商品');assert.equal(sheet.D6.f,undefined);assert.equal(sheet.F6.v,'缓存分组');assert.equal(sheet.F6.f,undefined);
  assert.equal(sheet.U6.f,'TODAY()');
});

test('export independently blocks unconfirmed fields and permits explicit confirmation without filling guesses',async()=>{
 const {source,analysis}=await fixture(),pending=Core.resolve(analysis,{'0003':MANUAL});
 assert.equal(pending.canExport,false);assert(Core.unconfirmedRows(pending).length>0);
 await assert.rejects(()=>Export(source,analysis,{...pending,canExport:true}),/未确认字段/);
 const reviewed=confirmedResolve(analysis,{'0003':MANUAL});
 const output=X.read(await Export(source,analysis,reviewed)).Sheets.维度原表;
 assert.equal(output.E2.v,'原日期');assert.equal(output.H2?.v??'','');assert.equal(output.V2.v,'');assert.equal(output.W2.v,'');
 const stale=structuredClone(reviewed);stale.confirmations={};
 await assert.rejects(()=>Export(source,analysis,stale),/未确认字段/);
});

test('manual confirmation fills only authorized original blanks and preserves source styles and comments',async()=>{
 const record=D.map(h=>({物料编码:'001',SKU:'NO-HISTORY',金蝶名称:'人工确认商品',金蝶创建时间:'2026-01-01',物料分组:'单独组',...MANUAL,三级分类:'',型号:'',销售区域:''}[h]??''));
 const book=makeBook(D,[record]);book.Sheets.维度原表.P2={t:'s',v:'',z:'@',c:[{a:'人工',t:'原空格说明'}]};
 const source=X.write(book,{type:'buffer',bookType:'xlsx'}),analysis=Core.analyze(book,null,{asOfDate:'2026-11-14'}),initial=Core.resolve(analysis),key=Core.rowKey(initial.rows[0]);
 const result=Core.resolve(analysis,{[key]:{三级分类:'已核实分类',型号:'001-型号',销售区域:'中国'}});assert.equal(result.canExport,true);
 const bytes=await Export(source,analysis,result),sheet=X.read(bytes,{cellNF:true}).Sheets.维度原表;
 assert.equal(sheet.P2.v,'已核实分类');assert.equal(sheet.P2.z,'@');assert.equal(sheet.P2.c[0].t,'原空格说明');assert.equal(sheet.Q2.v,'001-型号');assert.equal(sheet.T2.v,'中国');assert.equal(sheet.A2.v,'001');assert.equal(sheet.E2.v,'2026-01-01');assert.equal(sheet.U2.f,'TODAY()');
});
