(function(root,factory){
  if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/jszip.min.js'),require('./supplier-balances-core.js'));else root.SupplierBalancesRead=factory(root.JSZip,root.SupplierBalancesCore);
})(typeof globalThis!=='undefined'?globalThis:this,function(Zip,Core){
  'use strict';
  const norm=Core.norm;
  function decode(s){return String(s).replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi,(_,v)=>v[0]==='#'?String.fromCodePoint(v[1].toLowerCase()==='x'?parseInt(v.slice(2),16):Number(v.slice(1))):({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"})[v.toLowerCase()]);}
  function attrs(s){const out={};for(const m of s.matchAll(/([\w:.-]+)\s*=\s*(["'])(.*?)\2/g))out[m[1]]=decode(m[3]);return out;}
  const runs=s=>[...s.matchAll(/<(?:\w+:)?t\b[^>]*>([\s\S]*?)<\/(?:\w+:)?t>/g)].map(m=>decode(m[1])).join('');
  // Finance exports can exceed the JS string limit. Never inflate an entire worksheet into a string.
  function streamElements(file,tag,visit){return new Promise((resolve,reject)=>{
    let pending='',done=false,count=0;
    const stream=file.internalStream('string'),re=new RegExp('<(?:\\w+:)?'+tag+'\\b[^>]*(?:\\/>|>[\\s\\S]*?<\\/(?:\\w+:)?'+tag+'>)','g');
    const fail=e=>{if(!done){done=true;stream.pause();reject(e);}};
    stream.on('data',chunk=>{if(done)return;try{
      pending+=chunk;re.lastIndex=0;let m,end=0;
      while((m=re.exec(pending))){end=re.lastIndex;count++;if(visit(m[0],count)===false){done=true;stream.pause();resolve(count);return;}}
      if(end)pending=pending.slice(end);else {const start=pending.search(new RegExp('<(?:\\w+:)?'+tag+'\\b'));if(start>0)pending=pending.slice(start);else if(start<0)pending=pending.slice(-80);}
      if(pending.length>16*1024*1024)throw Error('单行内容超过16MB，无法安全读取，请清理异常单元格。');
    }catch(e){fail(e);}}).on('error',fail).on('end',()=>{if(!done){done=true;resolve(count);}}).resume();
  });}
  function rowCells(xml,shared){
    const a=attrs(xml.slice(0,xml.indexOf('>'))),cells={};
    for(const m of xml.matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)){
      const c=attrs(m[1]),body=m[2]||'',col=(c.r||'').replace(/\d/g,''),v=body.match(/<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v>/)?.[1];
      if(!col)continue;
      if(c.t==='e'||(/<(?:\w+:)?f\b/.test(body)&&(v==null||v==='')))cells[col]={error:c.t==='e'?decode(v||'公式错误'):'公式无计算结果'};
      else if(c.t==='s'){const index=Number(v);cells[col]=v!=null&&Number.isInteger(index)&&shared[index]!=null?shared[index]:{error:'共享文本索引失效'};}
      else if(c.t==='inlineStr')cells[col]=runs(body);
      else cells[col]=v==null?'':decode(v);
    }
    return {row:Number(a.r),cells};
  }
  const fields={
    orders:{name:['供应商','供应商名称'],org:['采购组织'],doc:['采购订单号'],date:['采购日期']},
    receipts:{name:['供应商','供应商名称'],org:['采购组织'],doc:['采购入库号'],date:['入库日期'],qty:['采购入库数量']},
    finance:{name:['往来单位名称'],code:['往来单位编码'],desc:['业务描述'],type:['单据类型'],ledger:['立账类型'],date:['业务日期'],currency:['本位币币别'],amount:['本位币本期发生额'],doc:['单据编码']},
    internal:{name:['供应商名称'],doc:['单据编号'],type:['单据类型'],status:['单据状态'],date:['业务日期'],currency:['币别'],amount:['单据抬头价税合计(元)'],exportDate:['导出日期'],sourceFile:['来源文件'],sourceColumn:['来源列']}
  };
  function headers(cells,previous,kind){
    const labels={},column=c=>[...c].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0);let group='';
    for(const c of [...new Set([...Object.keys(cells),...Object.keys(previous)])].sort((a,b)=>column(a)-column(b))){
      if(norm(previous[c]))group=norm(previous[c]);let label=norm(cells[c]);
      if(kind==='finance'&&['币别','本期发生额'].includes(label)&&group==='本位币')label='本位币'+label;
      labels[c]=label.replace(/[·\s]/g,'');
    }
    const mapping={},missing=[],duplicate=[];
    for(const [key,aliases] of Object.entries(fields[kind])){const found=Object.keys(labels).filter(c=>aliases.map(norm).includes(labels[c]));if(!found.length)missing.push(aliases[0]);else if(found.length>1)duplicate.push(aliases[0]);else mapping[key]=found[0];}
    for(const [key,label] of [['org','结算组织'],['entry','分录内码']])if(!mapping[key])mapping[key]=Object.keys(labels).find(c=>labels[c]===label);
    return {mapping,missing,duplicate};
  }
  async function open(buffer){
    let zip;try{zip=await Zip.loadAsync(buffer);}catch(_){throw Error('不是有效的xlsx工作簿，或文件已损坏。');}
    const shared=[];if(zip.file('xl/sharedStrings.xml'))await streamElements(zip.file('xl/sharedStrings.xml'),'si',xml=>{shared.push(runs(xml));});
    const workbook=await zip.file('xl/workbook.xml')?.async('string'),rels=await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
    if(!workbook||!rels)throw Error('缺少工作簿结构，请另存为xlsx后重新上传。');
    if(/date1904\s*=\s*["'](?:1|true)/.test(workbook))throw Error('暂不支持1904日期系统，请在Excel中改为1900日期系统后另存。');
    const targets={};for(const m of rels.matchAll(/<Relationship\b([^>]*)\/?\s*>/g)){const a=attrs(m[1]);if(a.TargetMode==='External')continue;const parts=(a.Target.startsWith('/')?a.Target.slice(1):'xl/'+a.Target).split('/'),out=[];for(const part of parts){if(part==='..')out.pop();else if(part&&part!=='.')out.push(part);}targets[a.Id]=out.join('/');}
    const sheets=[...workbook.matchAll(/<sheet\b([^>]*)\/?\s*>/g)].map(m=>{const a=attrs(m[1]);return {name:a.name,path:targets[a['r:id']]};});
    return {zip,shared,sheets};
  }
  async function readSheet(opened,descriptor,kind,filename,progress){
    const file=opened.zip.file(descriptor.path||'');if(!file)throw Error(`${filename} / ${descriptor.name}：工作表数据不存在。`);
    const source={filename,sheet:descriptor.name,rows:[],identities:[],period:null};
    let previous={},mapping=null,best=null,count=0,identitySet=new Set();
    await streamElements(file,'row',xml=>{
      const row=rowCells(xml,opened.shared);count++;
      if(count%5000===0)progress?.(`${descriptor.name}：已读取 ${count} 行`);
      if(!mapping){
        for(const value of Object.values(row.cells)){const p=Core.period(value);if(p){if(source.period&&(p.start!==source.period.start||p.end!==source.period.end))throw Error(`${filename} / ${descriptor.name}：发现不一致的时间范围。`);source.period=p;}}
        const found=headers(row.cells,previous,kind);
        if(!best||found.missing.length+found.duplicate.length<best.missing.length+best.duplicate.length)best=found;
        if(!found.missing.length&&!found.duplicate.length){mapping=found.mapping;source.headerRow=row.row;}
        previous=row.cells;if(count>=50&&!mapping)return false;return;
      }
      const data={row:row.row};for(const [key,col] of Object.entries(mapping))if(col)data[key]=row.cells[col]??'';
      if(!Object.entries(data).some(([k,v])=>k!=='row'&&v!==''))return;
      if(norm(data.name)===norm(fields[kind].name[0]))return;
      if(/^(?:合计|总计|小计|本期合计|期初余额|期末余额)$/.test(norm(data.name)))return;
      for(const key of ['name','code','desc','type','ledger','currency','status','doc'])if(data[key]?.error)throw Error(`${filename} / ${descriptor.name}!${mapping[key]}${row.row}：${data[key].error}，请重算并保存源文件。`);
      if(kind==='finance'){
        if(norm(data.name)&&norm(data.code)){
          const key=JSON.stringify([norm(data.name),norm(data.code)]);if(!identitySet.has(key)){source.identities.push({name:data.name,code:data.code,row:data.row});identitySet.add(key);}
        }
        if(norm(data.desc)!=='应付款发生额'||norm(data.type)!=='标准应付单'||norm(data.ledger)!=='财务应付'||norm(data.currency)!=='人民币')return;
        if(!norm(data.name))throw Error(`${filename} / ${descriptor.name} 第 ${row.row} 行：有效采购应付明细缺少往来单位名称。`);
        if(!norm(data.code)){const key=norm(data.name)+'|missing';if(!identitySet.has(key)){source.identities.push({name:data.name,code:'',row:data.row});identitySet.add(key);}}
      }
      source.rows.push(data);
    });
    if(!mapping)return {unrecognized:true,sheet:descriptor.name,missing:best?.missing||Object.values(fields[kind]).map(a=>a[0]),duplicate:best?.duplicate||[]};
    progress?.(`${descriptor.name}：读取完成，共 ${count} 行`);return source;
  }
  async function read(buffer,role,filename,progress){
    const opened=await open(buffer),named=name=>opened.sheets.filter(s=>norm(s.name)===norm(name));
    const required=async(name,kind)=>{const matches=named(name);if(matches.length!==1)throw Error(`${filename}：需要唯一的“${name}”工作表。`);const source=await readSheet(opened,matches[0],kind,filename,progress);if(source.unrecognized)throw Error(`${filename} / ${name}：缺少或无法唯一识别表头 ${[...source.missing,...source.duplicate.map(v=>v+'（重复）')].join('、')}`);return source;};
    if(role==='purchases')return {orders:await required('采购订单汇总','orders'),receipts:await required('采购入库汇总','receipts'),sheets:opened.sheets.map(s=>s.name)};
    const candidates=[],rejected=[];
    for(const s of opened.sheets.filter(s=>norm(s.name)!==norm('内部交易应付单'))){const value=await readSheet(opened,s,'finance',filename,progress);if(value.unrecognized)rejected.push(value);else candidates.push(value);}
    if(candidates.length!==1)throw Error(candidates.length?`${filename}：多个往来明细工作表均符合表头，来源不唯一：${candidates.map(s=>s.sheet).join('、')}`:`${filename}：未识别到往来明细两层表头。${rejected.map(r=>r.sheet+' 缺少 '+[...r.missing,...r.duplicate.map(v=>v+'（重复）')].join('、')).join('；')}`);
    const source=candidates[0];source.internal=named('内部交易应付单').length?await required('内部交易应付单','internal'):null;source.sheets=opened.sheets.map(s=>s.name);return source;
  }
  return {read,rowCells,streamElements,headers};
});
