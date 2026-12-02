const assert=require('node:assert/strict'),path=require('node:path');
const {chromium}=require(process.env.PLAYWRIGHT_MODULE||'playwright');
const X=require('../vendor/xlsx.full.min.js');
const C=require('../funds-core.js'),{fixtures}=require('./funds-fixtures.cjs');

(async()=>{
 const browser=await chromium.launch({headless:true,executablePath:process.env.CHROME_PATH||'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 try{
  const base=process.env.QA_URL||'http://127.0.0.1:8940/',page=await browser.newPage();
  await page.route('**/*',route=>new URL(route.request().url()).origin===new URL(base).origin?route.continue():route.abort());
  await page.goto(new URL('funds.html',base).href);
  await page.addScriptTag({path:path.resolve('funds-export.js')});
  const exportBytes=async(bytes,result)=>Buffer.from(await page.evaluate(async({bytes,result})=>[...new Uint8Array(await (await FundsExport(Uint8Array.from(bytes),result)).arrayBuffer())],{bytes:[...bytes],result}));
  const xmlCell=async(bytes,address)=>page.evaluate(async({bytes,address})=>{
   const zip=await JSZip.loadAsync(Uint8Array.from(bytes)),p=new DOMParser(),s=new XMLSerializer(),doc=p.parseFromString(await zip.file('xl/worksheets/sheet1.xml').async('string'),'application/xml');
   return s.serializeToString([...doc.getElementsByTagNameNS('*','c')].find(c=>c.getAttribute('r')===address));
  },{bytes:[...bytes],address});

  for(const date1904 of [false,true])for(const headerRow of [0,1]){
   const serial=(Date.UTC(2026,10,13)-Date.UTC(1899,11,30))/86400000-(date1904?1462:0),h=headerRow+1,r=h+1;
   const headers=Array.from({length:29},(_,c)=>c===0?'供应商':'字段'+(c+1)),source=X.utils.aoa_to_sheet([...(headerRow?[['谈判付款计划']]:[]),headers]);
   for(const c of ['B','F','AA','AB','AC'])source[c+h]={t:'n',v:serial,z:c==='AA'?'yyyy"年"m"月"':'yyyy-mm-dd'};
   source['F'+h].f='DATE(2026,11,13)';
   source['C'+h]={t:'s',v:'2026年11月13日'};
   source['D'+h]={t:'s',v:''};source['E'+h]={t:'n',v:0};
   source['AB'+h].c=[{a:'原作者',t:'保留表头说明'}];
   source['A'+r]={t:'s',v:'测试供应商'};source['B'+r]={t:'n',v:100.25,z:'#,##0.00'};
   source['B'+(r+1)]={t:'n',v:0,z:'#,##0.00'};source['B'+(r+2)]={t:'n',v:-25,z:'#,##0.00'};
   source['AA'+r]={t:'n',v:serial,z:'yyyy-mm-dd'};source['AB'+r]={t:'n',v:100.25,f:'B'+r};
   source['H'+r]={t:'n',v:75.25,f:'SUM(B'+r+':B'+(r+2)+')'};
   source['!ref']='A1:AC'+(r+2);
   const book=X.utils.book_new();book.Workbook={WBProps:{date1904}};X.utils.book_append_sheet(book,source,'谈判付款');
   const input=Buffer.from(await page.evaluate(async({bytes,address})=>{
    const zip=await JSZip.loadAsync(Uint8Array.from(bytes)),p=new DOMParser(),s=new XMLSerializer(),all=(d,n)=>[...d.getElementsByTagNameNS('*',n)];
    const doc=p.parseFromString(await zip.file('xl/worksheets/sheet1.xml').async('string'),'application/xml'),styles=p.parseFromString(await zip.file('xl/styles.xml').async('string'),'application/xml'),xfs=all(styles,'cellXfs')[0],cell=all(doc,'c').find(c=>c.getAttribute('r')===address);
    const xf=xfs.children[Number(cell.getAttribute('s')||0)].cloneNode(true);xf.setAttribute('numFmtId','31');cell.setAttribute('s',xfs.children.length);xfs.append(xf);xfs.setAttribute('count',xfs.children.length);
    zip.file('xl/styles.xml',s.serializeToString(styles));zip.file('xl/worksheets/sheet1.xml',s.serializeToString(doc));return [...await zip.generateAsync({type:'uint8array'})];
   },{bytes:[...X.write(book,{type:'buffer',bookType:'xlsx'})],address:'B'+h}));
   const result={normalHeaders:['供应商名称'],normalRows:[],reviewHeaders:['核对说明'],reviewRows:[],negotiated:{sheetName:'谈判付款',headerRow,headers,rows:[],updates:[],sourceRange:X.utils.decode_range(source['!ref']),managedColumns:Array.from({length:28},(_,c)=>c),columnOrder:headers.map((_,c)=>c)}};
   const originalCustom=await xmlCell(input,'AC'+h);
   const verify=async bytes=>{
    const saved=X.read(bytes,{cellNF:true}),sheet=saved.Sheets.谈判付款;
    assert.equal(saved.Workbook.WBProps.date1904,date1904);
    for(const col of ['B','F','AA','AB']){
     const cell=sheet[col+h];assert.equal(cell.t,'s',col+h+' 日期表头必须是文本，不能参与选区求和');assert.equal(cell.v,'2026年11月13日');assert.equal(cell.z,'@');
    }
    assert.equal(sheet['F'+h].f,'TEXT(DATE(2026,11,13),"yyyy""年""m""月""d""日""")','公式日期表头保留动态日期计算，重复导出不重复包裹');
    assert.equal(sheet['C'+h].t,'s');assert.equal(sheet['C'+h].v,'2026年11月13日');
    assert.equal(sheet['D'+h]?.v??'','');assert.equal(sheet['E'+h].t,'n');assert.equal(sheet['E'+h].v,0);
    assert.equal(sheet['AB'+h].c[0].t,'保留表头说明');
    assert.equal(sheet['AA'+r].t,'n');assert.equal(sheet['AA'+r].v,serial,'正文原日期保留');
    assert.equal(sheet['AB'+r].f,'B'+r);assert.equal(sheet['AB'+r].v,100.25,'金额公式保留');
    assert.equal(sheet['H'+r].f,'SUM(B'+r+':B'+(r+2)+')');assert.equal(sheet['H'+r].t,'n');assert.equal(sheet['H'+r].v,75.25,'正文金额求和公式及结果不变');
    const values=Array.from({length:4},(_,i)=>sheet['B'+(h+i)]);assert.equal(values.filter(c=>c?.t==='n').reduce((sum,c)=>sum+c.v,0),75.25,'包含日期表头的选区只汇总金额');
    assert.deepEqual(values.slice(1).map(c=>[c.t,c.v]),[['n',100.25],['n',0],['n',-25]]);
    assert.equal(await xmlCell(bytes,'AC'+h),originalCustom,'未管理自定义日期表头的原生 XML 不变');
   };
   const output=await exportBytes(input,result);await verify(output);
   await verify(await exportBytes(output,result));
   assert.equal(X.read(input).Sheets.谈判付款['B'+h].t,'n','输入源文件不变');
   if(!date1904&&!headerRow)for(const type of ['shared','array']){
    const complex=Buffer.from(await page.evaluate(async({bytes,type})=>{
     const zip=await JSZip.loadAsync(Uint8Array.from(bytes)),p=new DOMParser(),s=new XMLSerializer(),doc=p.parseFromString(await zip.file('xl/worksheets/sheet1.xml').async('string'),'application/xml');
     const cell=[...doc.getElementsByTagNameNS('*','c')].find(c=>c.getAttribute('r')==='F1'),f=cell.getElementsByTagNameNS('*','f')[0];
     f.setAttribute('t',type);f.setAttribute('ref','F1:F1');if(type==='shared')f.setAttribute('si','7');
     zip.file('xl/worksheets/sheet1.xml',s.serializeToString(doc));return [...await zip.generateAsync({type:'uint8array'})];
    },{bytes:[...input],type}));
    await assert.rejects(()=>exportBytes(complex,result),/日期表头 F1.*共享或数组公式/,type+' 日期公式不静默改写');
   }
  }
  // Generated dates must use the destination workbook's date system.
  for(const date1904 of [false,true]){
   const serial=stamp=>(Date.parse(stamp+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000,offset=date1904?1462:0;
   const native=(stamp,month=false)=>({t:'n',v:serial(stamp),z:month?'yyyy"年"m"月"':C.DATE_FORMAT}),text=v=>({t:'s',v}),amount=v=>({t:'n',v,z:'#,##0.00'});
   const headers=['登记月份','应付时间','预估时间','开票时间','申请日期','申请付款的日期','提交时间汇总','本次申请付款金额','已付金额','剩余金额','备注','对公付款0A流程号'];
   const rows=[
    [native('2026-11-01',true),native('2026-11-18'),text(''),native('2026-11-03'),native('2026-11-05'),text('2026/11/09周'),text('1、2026年11月5日－100.25'),amount(100.25),amount(25),{...amount(75.25),f:'H2-I2'},text('保留说明'),text('MDST-DGFK20261101001')],
    [text(''),text(''),native('2026-12-15',true),text('11月6日'),text('2026年11月5日；2026年11月9日'),text('2026/12/14周'),text('1、2026年11月5日－0.00\n2、2026年11月9日－0.00'),amount(0),amount(0),amount(0),text('月份只显示年月'),text('00000123')],
    [text('历史订单'),text('未对账待定'),text(''),text(''),text(''),text('日期待确认'),text(''),amount(1),amount(0),amount(1),text('异常日期保留原文'),text('未提交OA')],
    [native('2027-01-01',true),text(''),native('2027-01-08'),text(''),text(''),text('2026/02/30周'),text(''),amount(2),amount(0),amount(2),text('非法周日期不猜测'),text('MDST-DGFK20270101001')]
   ];
   const source=X.utils.aoa_to_sheet([['供应商','原日期','金额'],['测试供应商',serial('2026-11-13')-offset,100.25]]);source.B2.z='yyyy-mm-dd';
   const retained=X.utils.aoa_to_sheet([['原日期','说明'],[serial('2026-11-13')-offset,'原工作表内容']]);retained.A2.z='yyyy-mm-dd';retained.A2.f='DATE(2026,11,13)';
   const book=X.utils.book_new();book.Workbook={WBProps:{date1904}};X.utils.book_append_sheet(book,source,'谈判付款');X.utils.book_append_sheet(book,retained,'原工作表');
   const input=Buffer.from(X.write(book,{type:'buffer',bookType:'xlsx'}));
   const result={normalHeaders:headers,normalRows:rows,reviewHeaders:['核对说明'],reviewRows:[[text('保留核对说明')]],progressHeaders:['申请日期','应付时间'],progressRows:[
    [{...native('2026-11-05'),z:'yyyy-mm-dd'},native('2026-11-18')],[text(''),text('')],[text('日期未知'),text('未对账待定')]
   ],highlights:{normalRows:[2]},negotiated:{sheetName:'谈判付款',headerRow:0,headers:['供应商','原日期','金额'],rows:[],updates:[],managedColumns:[],columnOrder:[0,1,2],sourceRange:X.utils.decode_range(source['!ref'])}};
   const originalResult=JSON.stringify(result),originalSourceDate=await xmlCell(input,'B2');
   const expectedDates=[['A2','2026-11-01','2026年11月'],['B2','2026-11-18','2026年11月18日'],['D2','2026-11-03','2026年11月3日'],['E2','2026-11-05','2026年11月5日'],['F2','2026-11-09','2026/11/09周'],['C3','2026-12-15','2026年12月'],['F3','2026-12-14','2026/12/14周'],['A5','2027-01-01','2027年1月'],['C5','2027-01-08','2027年1月8日']];
   const verify=async bytes=>{
    const saved=X.read(bytes,{cellNF:true,cellStyles:true}),normal=saved.Sheets.正常付款;
    assert.equal(saved.Workbook.WBProps.date1904,date1904);
    for(const [address,stamp,display]of expectedDates){
     const cell=normal[address];assert.equal(cell.t,'n',address+'应为真实Excel日期');assert.equal(cell.v,serial(stamp)-offset,address+'按目标工作簿日期体系保存');assert(X.SSF.is_date(cell.z),address+'应有日期格式');assert.equal(X.SSF.format(cell.z,cell.v,{date1904}),display);
    }
    for(const address of ['C2','A3','B3','C4','D4','E4'])assert.equal(normal[address]?.v??'','','空白日期不能补成零或默认日期');
    for(const [address,value]of [['D3','11月6日'],['E3','2026年11月5日；2026年11月9日'],['A4','历史订单'],['B4','未对账待定'],['F4','日期待确认'],['F5','2026/02/30周']]){assert.equal(normal[address].t,'s');assert.equal(normal[address].v,value,'复合或异常日期必须保留原文');}
    assert.equal(normal.G2.v,rows[0][6].v);assert.equal(normal.G3.v,rows[1][6].v,'日期加金额的汇总不是单一日期');
    for(const [address,value]of [['H2',100.25],['I2',25],['J2',75.25],['H3',0]]){assert.equal(normal[address].t,'n');assert.equal(normal[address].v,value);assert.equal(normal[address].z,'#,##0.00');}
    assert.equal(normal.J2.f,'H2-I2');assert.equal(normal.L3.t,'s');assert.equal(normal.L3.v,'00000123');
    assert.equal(normal['!autofilter'].ref,'A1:L5');assert(normal['!cols'].every(c=>c.width>=12));
    for(let c=0;c<headers.length;c++)assert.equal(normal[X.utils.encode_cell({r:1,c})].s.fgColor.rgb,'FF0000','整行标红仍覆盖日期列');
    const progress=saved.Sheets.付款进度整理;
    assert.equal(progress.A2.t,'n');assert.equal(progress.A2.v,serial('2026-11-05')-offset);assert.equal(progress.A2.z,'yyyy-mm-dd');
    assert.equal(X.SSF.format(progress.A2.z,progress.A2.v,{date1904}),'2026-11-05');
    assert.equal(progress.A3?.v??'','');assert.equal(progress.A4.t,'s');assert.equal(progress.A4.v,'日期未知');
    assert.equal(progress.B2.t,'s');assert.equal(progress.B2.v,'2026年11月18日');assert.equal(progress.B2.z,'@');
    assert.equal(await xmlCell(bytes,'B2'),originalSourceDate,'谈判原日期单元格不改变');
    const originalXml=await page.evaluate(async({input,output})=>{
     const before=await JSZip.loadAsync(Uint8Array.from(input)),after=await JSZip.loadAsync(Uint8Array.from(output));
     return [await before.file('xl/worksheets/sheet2.xml').async('string'),await after.file('xl/worksheets/sheet2.xml').async('string')];
    },{input:[...input],output:[...bytes]});
    assert.equal(originalXml[1],originalXml[0],'原样保留工作表的日期、公式及XML不变');
   };
   const output=await exportBytes(input,result);await verify(output);await verify(await exportBytes(output,result));
   assert.equal(JSON.stringify(result),originalResult,'导出不改核心日期、排序、金额或来源结果');
  }
  const sample=await fixtures(),inputs=Object.fromEntries(['ledger','applications','negotiated','oa'].map(role=>[role,{name:role+'.xlsx',book:X.read(sample[role],{cellNF:true,cellStyles:true})}]));
  inputs.negotiated.sheetName=sample.sheetName;
  const schedule=inputs.negotiated.book.Sheets[sample.sheetName];schedule.P1.z='m/d/yy';schedule.Q1.z='yyyy"年"m"月"';
  const actualInput=Buffer.from(X.write(inputs.negotiated.book,{type:'buffer',bookType:'xlsx'})),actualResult=C.build(inputs);
  const actualOutput=await exportBytes(actualInput,actualResult),reopened=X.read(actualOutput,{cellNF:true,cellStyles:true});
  const rebuilt=C.build({...inputs,negotiated:{name:'再次上传.xlsx',book:reopened,sheetName:'谈判付款'}});
  for(const column of [15]){
   const address=X.utils.encode_cell({r:0,c:column});
   assert.equal(reopened.Sheets.谈判付款[address].t,'s');
   assert.equal(reopened.Sheets.谈判付款[address].v,X.SSF.format(C.DATE_FORMAT,schedule[address].v));
   assert(actualResult.negotiated.managedColumns.includes(column));assert(rebuilt.negotiated.managedColumns.includes(column),'重新导入后仍识别为付款日期列：'+address);
  }
  assert.equal(reopened.Sheets.谈判付款.Q1.t,'n','仅年月格式未声明具体付款日期，保留原表列');
  assert.equal(reopened.Sheets.谈判付款.Q1.v,schedule.Q1.v);
  assert.equal(reopened.Sheets.谈判付款.Q1.z,schedule.Q1.z);
  assert(!actualResult.negotiated.managedColumns.includes(16));
  assert.deepEqual(rebuilt.negotiated.managedColumns,actualResult.negotiated.managedColumns,'文本日期回读不会丢失或增加业务列');
  const rebuiltOutput=X.read(await exportBytes(actualOutput,rebuilt),{cellNF:true});
  for(const address of ['P1','Q1'])assert.equal(rebuiltOutput.Sheets.谈判付款[address].v,reopened.Sheets.谈判付款[address].v);
  console.log('PASS: normal-payment native dates and unchanged display across 1900/1904 systems; blanks/months/composite text/amounts/other sheets preserved; negotiated date headers remain text with formulas, comments, custom columns and repeated exports preserved');
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
