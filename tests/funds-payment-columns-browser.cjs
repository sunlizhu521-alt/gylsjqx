const assert=require('node:assert/strict'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js'),Zip=require('../vendor/jszip.min.js');
const {fixtures,NORMAL_HEADERS}=require('./funds-fixtures.cjs');
const LEADING=['对接人','供应商全称','付款主体','合同编号','本次申请付款金额','付款事由','应付时间','账期'];
const cell=v=>({t:typeof v==='number'?'n':'s',v});
const write=book=>Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
const read=bytes=>X.read(bytes,{cellNF:true,cellStyles:true});

(async()=>{
 const base=process.env.QA_URL||'http://127.0.0.1:8940/',browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const page=await browser.newPage();await page.route('**/*',r=>new URL(r.request().url()).origin===new URL(base).origin?r.continue():r.abort());
  await page.goto(new URL('funds.html',base).href);await page.addScriptTag({path:path.resolve('funds-export.js')});
  const exportBytes=async(bytes,result)=>Buffer.from(await page.evaluate(async({bytes,result})=>[...new Uint8Array(await(await FundsExport(Uint8Array.from(bytes),result)).arrayBuffer())],{bytes:[...bytes],result}));
  const headers=['供应商名称','申请付款金额','已付金额','剩余金额','摘要','对公付款0A流程号','应付款时间','付款主体','跟单员','谈判明细','2026年12月7日','2027年1月4日','人工备注','人工公式','人工合并','账期'];
  const source=X.utils.aoa_to_sheet([headers,['甲公司',100,20,80,'货款','MDST-DGFK20261204001','2026-12-25','甲主体','李奇','1、12月7日－40.00\n2、1月4日－60.00',40,60,'保留尾列',100,'保留合并','票到30天'],['乙公司',50,0,50,'预付款','MDST-DGFK20261204002','2026-12-15','乙主体','徐英','1、12月7日－50.00',50,0,'另一原值',50,'','现款']]);
  source.D2={t:'n',v:80,f:'B2-C2'};source.N2={t:'n',v:100,f:'SUM(K2:L2)'};
  source.M2.c=[{a:'原作者',t:'人工备注请保留'}];source.L2.c=[{a:'原作者',t:'1月4日－已支付'}];
  source['!merges']=[{s:{r:1,c:14},e:{r:2,c:14}}];source['!cols']=headers.map((_,c)=>({wch:18+c,...(c===14?{hidden:true}:{})}));source['!rows']=[{hpt:35},{hpt:66},{hpt:45}];source['!autofilter']={ref:'A1:P3'};
  const book=X.utils.book_new();X.utils.book_append_sheet(book,source,'12月谈判付款');const auxiliary=X.utils.aoa_to_sheet([['原表引用'],[100],[2]]);auxiliary.A2.f="'12月谈判付款'!B2";auxiliary.A3.f='COLUMN(B2)';X.utils.book_append_sheet(book,auxiliary,'辅助说明');
  book.Workbook={Names:[{Name:'原申请金额',Ref:"'12月谈判付款'!$B$2"}]};
  const z=await Zip.loadAsync(write(book));let styles=await z.file('xl/styles.xml').async('string');
  const fillCount=Number(styles.match(/<fills count="(\d+)">/)[1]),xfCount=Number(styles.match(/<cellXfs count="(\d+)">/)[1]);
  styles=styles.replace(/<fills count="\d+">/,`<fills count="${fillCount+2}">`).replace('</fills>','<fill><patternFill patternType="solid"><fgColor rgb="FF00CC99"/><bgColor rgb="FF00CC99"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill></fills>');
  styles=styles.replace(/<cellXfs count="\d+">/,`<cellXfs count="${xfCount+2}">`).replace('</cellXfs>',[fillCount,fillCount+1].map(fillId=>`<xf numFmtId="0" fontId="0" fillId="${fillId}" borderId="0" xfId="0" applyFill="1"><alignment horizontal="left" wrapText="1"/></xf>`).join('')+'</cellXfs>');
  z.file('xl/styles.xml',styles);let xml=await z.file('xl/worksheets/sheet1.xml').async('string');
  xml=xml.replace(/<c r="M2"[^>]*>/,`<c r="M2" s="${xfCount}" t="str">`).replace(/<c r="L2"[^>]*>/,`<c r="L2" s="${xfCount+1}">`);
  z.file('xl/worksheets/sheet1.xml',xml);const input=await z.generateAsync({type:'nodebuffer'}),original=Buffer.from(input);
  const leadingColumns=[8,0,7,5,1,4,6,15],columnOrder=[...leadingColumns,...headers.map((_,c)=>c).filter(c=>!leadingColumns.includes(c))];
  const outputHeaders=headers.slice();leadingColumns.forEach((c,i)=>outputHeaders[c]=LEADING[i]);
  const result={normalHeaders:NORMAL_HEADERS,normalRows:[[...['李奇','甲公司','甲主体','MDST-DGFK20261204001',100,'货款','2026-12-25','票到30天'].map(cell),...NORMAL_HEADERS.slice(8).map(()=>cell(''))]],reviewHeaders:['核对说明'],reviewRows:[],highlights:{negotiatedCells:['K2'],normalRows:[2]},applicationComments:{K2:'申请日期（付款节奏跟进）：2026年12月4日'},negotiated:{sheetName:'12月谈判付款',headerRow:0,sourceRange:X.utils.decode_range('A1:P3'),headers:outputHeaders,leadingColumns,columnOrder,managedColumns:[0,1,2,3,4,5,6,7,8,9,10,11,15],batchLayout:true,rows:[1,2].map(r=>headers.map((_,c)=>source[X.utils.encode_cell({r,c})])),updates:leadingColumns.map((c,i)=>({address:X.utils.encode_cell({r:0,c}),cell:cell(LEADING[i])}))}};
  const out=await exportBytes(input,result),saved=read(out),s=saved.Sheets.谈判付款;
  assert.deepEqual(X.utils.sheet_to_json(s,{header:1})[0],columnOrder.map(c=>outputHeaders[c]));
  assert.deepEqual(X.utils.sheet_to_json(saved.Sheets.正常付款,{header:1})[0],NORMAL_HEADERS);
  assert.equal(s.A2.v,'李奇');assert.equal(s.B2.v,'甲公司');assert.equal(s.D2.v,'MDST-DGFK20261204001');assert.equal(s.E2.v,100);assert.equal(s.H2.v,'票到30天');
  assert.equal(s.J2.f,'E2-I2');assert.equal(s.J2.v,80);assert.equal(s.O2.f,'SUM(L2:M2)');assert.equal(s.O2.v,100);
  assert.equal(saved.Sheets.辅助说明.A2.f,"'谈判付款'!E2");assert.equal(saved.Sheets.辅助说明.A3.f,'COLUMN(B2)','无关原表的列位置公式不受影响');
  assert.equal(saved.Workbook.Names.find(n=>n.Name==='原申请金额').Ref,"'谈判付款'!$E$2");
  assert.equal(s.N2.v,'保留尾列');assert.equal(s.N2.c[0].t,'人工备注请保留');assert.equal(s.N2.s.fgColor.rgb.slice(-6),'00CC99');
  assert.equal(s.L2.s.fgColor.rgb.slice(-6),'FFFF00');assert.match(s.L2.c[0].t,/2026年12月4日/);assert.equal(s.M2.s.fgColor.rgb.slice(-6),'FF0000');assert.equal(s.M2.c[0].t,'1月4日－已支付');
  assert.deepEqual(s['!merges'],[{s:{r:1,c:15},e:{r:2,c:15}}]);assert(s['!cols'][15].hidden);assert.equal(s['!rows'][1].hpt,66);assert.equal(s['!autofilter'].ref,'A1:P3');
  assert(Buffer.from(input).equals(original),'原文件不改写');
  const layout=await page.evaluate(async bytes=>{const z=await JSZip.loadAsync(Uint8Array.from(bytes)),parse=t=>new DOMParser().parseFromString(t,'application/xml'),all=(d,n)=>[...d.getElementsByTagNameNS('*',n)],styles=parse(await z.file('xl/styles.xml').async('string')),xfs=all(styles,'cellXfs')[0],details={};for(const [name,path] of [['neg','xl/worksheets/sheet1.xml'],['normal','xl/worksheets/funds-normal.xml']]){const doc=parse(await z.file(path).async('string'));for(const c of all(doc,'c'))if(['D2','K2'].includes(c.getAttribute('r'))){const a=all(xfs.children[Number(c.getAttribute('s'))],'alignment')[0];details[name+c.getAttribute('r')]={wrap:a?.getAttribute('wrapText'),horizontal:a?.getAttribute('horizontal')};}}return details;},[...out]);
  assert.equal(layout.negD2.wrap,'0');assert.equal(layout.normalD2.wrap,'0');assert.equal(layout.negK2.horizontal,'left');assert.equal(layout.negK2.wrap,'1');
  for(let c=0;c<NORMAL_HEADERS.length;c++)assert.equal(saved.Sheets.正常付款[X.utils.encode_cell({r:1,c})].s.fgColor.rgb.slice(-6),'FF0000');

  const nextHeaders=X.utils.sheet_to_json(s,{header:1})[0],next={...result,applicationComments:{L2:result.applicationComments.K2},highlights:{negotiatedCells:['L2'],normalRows:[2]},negotiated:{...result.negotiated,sheetName:'谈判付款',headers:nextHeaders,sourceRange:X.utils.decode_range(s['!ref']),leadingColumns:[0,1,2,3,4,5,6,7],columnOrder:nextHeaders.map((_,i)=>i),managedColumns:result.negotiated.managedColumns.map(c=>columnOrder.indexOf(c)),updates:[],rows:[1,2].map(r=>nextHeaders.map((_,c)=>s[X.utils.encode_cell({r,c})]))}};
  const again=read(await exportBytes(out,next)).Sheets.谈判付款;for(const address of ['A2','D2','E2','H2','J2','K2','L2','M2','N2','O2','P2'])for(const key of ['t','v','f'])assert.equal(again[address]?.[key],s[address]?.[key],address+' 第二次导出 '+key);assert.deepEqual(again['!merges'],s['!merges']);assert.equal(again.N2.c[0].t,s.N2.c[0].t);
  // Newly added leading fields are absent from the source filter. The filter and
  // its sort range expand, while each existing filter/sort key follows its field.
  const addedBook=read(input),addedSheet=addedBook.Sheets['12月谈判付款'];addedSheet.I1=cell('人工对接记录');addedSheet.P1=cell('人工条款记录');
  addedBook.Workbook.Names=[...(addedBook.Workbook.Names||[]).filter(n=>n.Name!=='_xlnm._FilterDatabase'),{Name:'_xlnm._FilterDatabase',Sheet:0,Ref:"'12月谈判付款'!$A$1:$P$3"}];
  const addedZip=await Zip.loadAsync(write(addedBook));addedZip.file('xl/worksheets/sheet1.xml',(await addedZip.file('xl/worksheets/sheet1.xml').async('string')).replace(/<autoFilter ref="A1:P3"\s*\/>/,'<autoFilter ref="A1:P3"><filterColumn colId="12"><filters><filter val="保留尾列"/></filters></filterColumn><sortState ref="A2:P3"><sortCondition descending="1" ref="M2:M3"/></sortState></autoFilter>'));
  const addedHeaders=[...headers,'对接人','账期'];addedHeaders[8]='人工对接记录';addedHeaders[15]='人工条款记录';const addedLeading=[16,0,7,5,1,4,6,17];addedLeading.forEach((c,i)=>addedHeaders[c]=LEADING[i]);
  const addedResult={...result,negotiated:{...result.negotiated,headers:addedHeaders,leadingColumns:addedLeading,columnOrder:[...addedLeading,...addedHeaders.map((_,i)=>i).filter(c=>!addedLeading.includes(c))],managedColumns:[0,1,2,3,4,5,6,7,9,10,11,16,17],updates:[...addedLeading.map((c,i)=>({address:X.utils.encode_cell({r:0,c}),cell:cell(LEADING[i])})),{address:'Q2',cell:cell('李奇')},{address:'R2',cell:cell('30天')}]}};
  const added=await exportBytes(await addedZip.generateAsync({type:'nodebuffer'}),addedResult),addedSaved=read(added).Sheets.谈判付款;
  assert.equal(addedSaved['!ref'],'A1:R3');assert.equal(addedSaved['!autofilter'].ref,'A1:R3');assert.equal(addedSaved.A2.v,'李奇');assert.equal(addedSaved.H2.v,'30天');
  const filter=await page.evaluate(async bytes=>{const z=await JSZip.loadAsync(Uint8Array.from(bytes)),doc=new DOMParser().parseFromString(await z.file('xl/worksheets/sheet1.xml').async('string'),'application/xml'),first=n=>doc.getElementsByTagNameNS('*',n)[0];return {column:first('filterColumn')?.getAttribute('colId'),sort:first('sortState')?.getAttribute('ref'),key:first('sortCondition')?.getAttribute('ref')};},[...added]);
  assert.deepEqual(filter,{column:'14',sort:'A2:R3',key:'O2:O3'});assert.equal(read(added).Workbook.Names.find(n=>n.Name==='_xlnm._FilterDatabase').Ref,"'谈判付款'!$A$1:$R$3");
  await assert.rejects(()=>exportBytes(input,{...result,negotiated:{...result.negotiated,leadingColumns:undefined}}),/原列顺序不能变更/);
  await assert.rejects(()=>exportBytes(input,{...result,negotiated:{...result.negotiated,columnOrder:columnOrder.slice().reverse()}}),/前八列顺序无效/);
  const changeFormula=async formula=>{const zip=await Zip.loadAsync(input);zip.file('xl/worksheets/sheet1.xml',(await zip.file('xl/worksheets/sheet1.xml').async('string')).replace('<f>SUM(K2:L2)</f>','<f>'+formula+'</f>'));return zip.generateAsync({type:'nodebuffer'});};
  await assert.rejects(()=>changeFormula('INDEX(A2:I2,1,2)').then(bytes=>exportBytes(bytes,result)),/改变公式区域/);
  await assert.rejects(()=>changeFormula('COLUMN()').then(bytes=>exportBytes(bytes,result)),/列位置敏感公式/);
  await assert.rejects(()=>changeFormula('VLOOKUP(100,原申请金额,1,0)').then(bytes=>exportBytes(bytes,result)),/命名区域公式/);
  const safe=read(await exportBytes(await changeFormula('INDEX(K2:L2,1,2)'),result));assert.equal(safe.Sheets.谈判付款.O2.f,'INDEX(L2:M2,1,2)','整个区域平移且内部列序不变时保留位置函数');
  const indirect=await Zip.loadAsync(input);indirect.file('xl/worksheets/sheet2.xml',(await indirect.file('xl/worksheets/sheet2.xml').async('string')).replace('<f>COLUMN(B2)</f>','<f>INDIRECT(&quot;\'12月谈判付款\'!B2&quot;)</f>'));
  await assert.rejects(()=>indirect.generateAsync({type:'nodebuffer'}).then(bytes=>exportBytes(bytes,result)),/列位置敏感公式/,'跨表 INDIRECT 中的旧工作表名称也须阻止静默损坏');
  const merged=await Zip.loadAsync(input);merged.file('xl/worksheets/sheet1.xml',(await merged.file('xl/worksheets/sheet1.xml').async('string')).replace('<mergeCell ref="O2:O3"/>','<mergeCell ref="A2:P2"/>'));
  await assert.rejects(()=>merged.generateAsync({type:'nodebuffer'}).then(bytes=>exportBytes(bytes,result)),/内部列序/,'横向合并即使移动后连续，原首格位置改变也不得静默导出');
  const tableZip=await Zip.loadAsync(input),relationPath='xl/worksheets/_rels/sheet1.xml.rels';
  tableZip.file(relationPath,(await tableZip.file(relationPath).async('string')).replace('</Relationships>','<Relationship Id="rIdTable" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>'));
  tableZip.file('xl/tables/table1.xml','<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ref="A1:P3"><tableColumns>'+headers.map((h,i)=>`<tableColumn id="${i+1}" name="${h}"/>`).join('')+'</tableColumns></table>');
  await assert.rejects(()=>tableZip.generateAsync({type:'nodebuffer'}).then(bytes=>exportBytes(bytes,result)),/结构化表/);

  // Exercise the real core contract and its second-upload field recognition as well.
  const fixture=await fixtures(),first=await page.evaluate(async raw=>{const inputs={};for(const key of ['ledger','applications','negotiated','oa'])inputs[key]={name:key+'.xlsx',book:XLSX.read(Uint8Array.from(raw[key]),{cellNF:true,cellStyles:true})};inputs.negotiated.sheetName=raw.sheetName;const result=FundsCore.build(inputs);return {result,bytes:[...new Uint8Array(await(await FundsExport(Uint8Array.from(raw.negotiated),result)).arrayBuffer())]};},{...Object.fromEntries(['ledger','applications','negotiated','oa'].map(k=>[k,[...fixture[k]]])),sheetName:fixture.sheetName});
  const actual=read(Buffer.from(first.bytes));assert.deepEqual(X.utils.sheet_to_json(actual.Sheets.谈判付款,{header:1})[0].slice(0,8),LEADING);assert.deepEqual(X.utils.sheet_to_json(actual.Sheets.正常付款,{header:1})[0],NORMAL_HEADERS);assert.equal(actual.Sheets.谈判付款.H2.v,'票到30天');
  const second=await page.evaluate(({bytes,raw})=>{const inputs={};for(const key of ['ledger','applications','oa'])inputs[key]={name:key+'.xlsx',book:XLSX.read(Uint8Array.from(raw[key]),{cellNF:true,cellStyles:true})};inputs.negotiated={name:'重传.xlsx',sheetName:'谈判付款',book:XLSX.read(Uint8Array.from(bytes),{cellNF:true,cellStyles:true})};const result=FundsCore.build(inputs);return {leading:result.negotiated.leadingColumns,order:result.negotiated.columnOrder,normal:result.normalHeaders};},{bytes:first.bytes,raw:Object.fromEntries(['ledger','applications','oa'].map(k=>[k,[...fixture[k]]]))});
  assert.deepEqual(second.leading,[0,1,2,3,4,5,6,7]);assert.deepEqual(second.order,second.order.map((_,i)=>i));assert.deepEqual(second.normal,NORMAL_HEADERS);
  console.log('PASS: authorized payment columns, payment terms, source formula/comment/fill/merge preservation, headers and filters, repeated export/import, unsafe formulas/tables rejected');
 }finally{await browser.close();}
})().catch(e=>{console.error(e);process.exitCode=1;});
