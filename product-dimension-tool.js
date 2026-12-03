(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = window.ProductDimensionCore;
  const sources = {dimension:null,material:null};
  let analysis = null, result = null, busy = false, overrides = Object.create(null), confirmations = Object.create(null);
  let previewPage = 0, reviewPage = 0, pendingByRow = new Map(), invalidByRow = new Map(), originalByRow = new Map();
  const pageSize = 50;
  const rowKey = row => C.rowKey(row);
  function controls() {
    for (const kind of ['dimension','material']) $(kind+'File').disabled = busy;
    $('clear').disabled = busy || !sources.dimension && !sources.material;
    $('download').disabled = busy || !result?.canExport;
    $('review-filter').disabled=busy;
    $('preview-search').disabled=busy;
    $('review-search').disabled=busy;
    $('remove-material').disabled=busy || !sources.material;
    $('reviews').querySelectorAll('input,button').forEach(input=>{input.disabled=busy || input.dataset.blocked==='true';});
  }
  function invalidate() {
    analysis=result=null;overrides=Object.create(null);confirmations=Object.create(null);
    previewPage=reviewPage=0;pendingByRow=new Map();invalidByRow=new Map();originalByRow=new Map();$('preview-search').value='';$('review-search').value='';
    for(const id of ['result','issue-panel','review-panel']) $(id).hidden=true;
    for(const id of ['preview','issues','reviews']) $(id).replaceChildren();
    $('review-filter').value='pending';
    controls();
  }
  function table(headers,rows,container) {
    const t=document.createElement('table'), h=t.createTHead().insertRow(), b=t.createTBody();
    for(const text of headers) { const th=document.createElement('th');th.scope='col';th.textContent=text;h.append(th); }
    for(const values of rows) {const row=b.insertRow();for(const value of values) row.insertCell().textContent=value ?? '';}
    container.append(t);
  }
  function showIssues() {
    $('issues').replaceChildren();
    for(const issue of result.issues) {const li=document.createElement('li');li.textContent=issue.message;$('issues').append(li);}
    $('issue-panel').hidden=!result.issues.length;
    $('issue-panel').open=result.issues.some(issue=>issue.severity==='error');
  }
  const dateFields=['金蝶创建时间','当前日期'];
  const computedFields=['当前日期','上架时间（月）','生命周期'];
  const priceFields=['财务加权平均价','不含税结算价','结算价'];
  const optionalBlankFields=['三级分类','国家','销售区域'];
  function displayValue(row,header) {
    const value=row.values[analysis.headers.indexOf(header)];
    return dateFields.includes(header)&&typeof value==='number' ? XLSX.SSF.format('yyyy-mm-dd',value,{date1904:analysis.date1904}) : value ?? '';
  }
  function sourceLabel(rows) {
    return rows?.length ? `${analysis.dimensionSheet}原第${rows.slice(0,8).join('、')}行${rows.length>8?`等${rows.length}行`:''}` : '';
  }
  function paginate(rows,page,prev,next,label) {
    const total=Math.max(1,Math.ceil(rows.length/pageSize)),current=Math.min(page,total-1);
    $(prev).disabled=busy||current===0;$(next).disabled=busy||current===total-1;
    $(label).textContent=`第 ${current+1} / ${total} 页，共 ${rows.length} 条`;
    return {page:current,rows:rows.slice(current*pageSize,(current+1)*pageSize)};
  }
  function showPreview() {
    const query=$('preview-search').value.trim().toLowerCase();
    const columns=['物料编码','SKU','领星SKU','金蝶名称'].map(h=>analysis.headers.indexOf(h));
    const rows=query?result.rows.filter(row=>columns.some(c=>String(row.values[c]??'').toLowerCase().includes(query))):result.rows;
    const page=paginate(rows,previewPage,'preview-prev','preview-next','preview-page');previewPage=page.page;
    $('preview').replaceChildren();table(analysis.headers,page.rows.map(row=>analysis.headers.map(header=>displayValue(row,header))),$('preview'));
    $('preview-note').textContent='显示自动整理后的全部商品；下载包含所有原记录及新增商品。';
  }
  function showReviews() {
    const expanded=new Set(Array.from($('reviews').querySelectorAll('details.review[open]')).map(item=>item.dataset.rowKey));
    const focused=document.activeElement?.closest('#reviews input'),focusId=focused?.id;
    const selection=focused ? [focused.selectionStart,focused.selectionEnd] : null;
    $('reviews').replaceChildren();
    const rows=result.rows,pending=result.pendingFields || [];
    const rowIndices=new Map(rows.map((row,index)=>[rowKey(row),index]));
    const unconfirmed=new Set((result.unresolved||[]).map(rowKey));
    $('review-panel').hidden=!rows.length;
    $('pending-counts').textContent=pending.length ? `未确定字段共 ${pendingByRow.size} 行、${pending.length} 项；还有 ${unconfirmed.size} 行未确认。请查看现有信息后补填，或确认保留空白／原值；全部处理后允许下载。` : '没有未确定字段。';
    const query=$('review-search').value.trim().toLowerCase(),filter=$('review-filter').value;
    const searchColumns=['物料编码','SKU','领星SKU','金蝶名称'].map(h=>analysis.headers.indexOf(h));
    const filtered=rows.filter(row=>(filter==='all'||filter==='pending'&&unconfirmed.has(rowKey(row))||filter==='reviewed'&&pendingByRow.has(rowKey(row))&&!unconfirmed.has(rowKey(row)))&&(!query||searchColumns.some(c=>String(row.values[c]??'').toLowerCase().includes(query))));
    const page=paginate(filtered,reviewPage,'review-prev','review-next','review-page');reviewPage=page.page;
    const visible=page.rows;
    const visibleKeys=new Set(visible.map(rowKey));
    for(const key of expanded)if(!visibleKeys.has(key))expanded.delete(key);
    if(!visible.length){const p=document.createElement('p');p.className='muted';p.textContent=query?'没有符合搜索条件的商品。':'当前没有待确认商品。可切换到“已确认”或“全部商品”查看。';$('reviews').append(p);}
    for(const [index,row] of visible.entries()) {
      const missing=pendingByRow.get(rowKey(row))||[],missingFields=new Set(missing.map(item=>item.field)),invalidFields=new Set((invalidByRow.get(rowKey(row))||[]).map(item=>item.field));
      const key=rowKey(row),original=originalByRow.get(key),manual=overrides[key]||{};
      const card=document.createElement('details');card.className='review';card.dataset.code=row.code;card.dataset.rowKey=key;
      card.open=expanded.has(key)||(!expanded.size&&index===0);
      const summary=document.createElement('summary');summary.textContent=`${row.code} · ${displayValue(row,'金蝶名称')}（${missing.length?`${unconfirmed.has(key)?'待确认':'已确认保留'} ${missing.length} 项`:'已补全'}）`;card.append(summary);
      const provenance=document.createElement('p');provenance.className='muted';provenance.textContent=row.isNew?`${sources.material.filename} / ${analysis.materialSheet} 第${row.sourceRow}行`:`${sources.dimension.filename} / ${analysis.dimensionSheet} 第${row.sourceRow}行`;card.append(provenance);
      const contextTitle=document.createElement('h3');contextTitle.textContent='来源表现有信息';card.append(contextTitle);
      const context=document.createElement('dl');context.className='review-context';
      for(const [c,header] of analysis.headers.entries()) {
        if(computedFields.includes(header))continue;
        const value=original?.values[c];
        if(c>5&&(value==null||value===''))continue;
        const item=document.createElement('div'),label=document.createElement('dt'),content=document.createElement('dd');
        label.textContent=header;content.textContent=value==null||value===''?'（空白）':dateFields.includes(header)&&typeof value==='number'?XLSX.SSF.format('yyyy-mm-dd',value,{date1904:analysis.date1904}):String(value);
        item.append(label,content);context.append(item);
      }
      card.append(context);
      const grid=document.createElement('div');grid.className='editor-grid';
      const changedFields=new Set((row.updatedColumns||[]).map(c=>analysis.headers[c]));
      const mayBeBlank=header=>optionalBlankFields.includes(header)||header==='型号'&&C.modelMayBeBlank(row.values,analysis.headers);
      const editingFields=C.EDITABLE_HEADERS.map((header,fieldIndex)=>({header,fieldIndex})).filter(({header})=>row.isNew||missingFields.has(header)||changedFields.has(header)||filter==='all'&&mayBeBlank(header)&&!String(original?.values[analysis.headers.indexOf(header)]??'').trim());
      editingFields.sort((a,b)=>Number(missingFields.has(b.header))-Number(missingFields.has(a.header)));
      for(const {fieldIndex,header} of editingFields) {
        const meta=row.fields?.[header] || {},wrap=document.createElement('div');wrap.className='editor-field';
        const label=document.createElement('label'),input=document.createElement('input');
        const sourceCell=original?.cells[analysis.headers.indexOf(header)];
        const editable=row.isNew||header!=='金蝶创建时间'&&!priceFields.includes(header)&&!sourceCell?.f&&sourceCell?.t!=='e'&&(sourceCell?.v==null||sourceCell.v==='');
        input.type='text';input.id=`edit-${rowIndices.get(rowKey(row))}-${fieldIndex}`;input.dataset.code=row.code;input.dataset.field=header;
        let shown=displayValue(row,header);
        if(header==='金蝶创建时间'&&missingFields.has(header)){
          const raw=original?.values[analysis.headers.indexOf(header)];
          shown=typeof raw==='number'?XLSX.SSF.format('yyyy-mm-dd',raw,{date1904:analysis.date1904}):raw??shown;
        }
        input.autocomplete='off';input.value=String(Object.hasOwn(manual,header)?manual[header]:shown);input.setAttribute('aria-invalid',String(invalidFields.has(header)));input.readOnly=!editable;
        if(priceFields.includes(header))input.inputMode='decimal';
        label.htmlFor=input.id;label.textContent=header;
        const suggestions=document.createElement('datalist');suggestions.id=input.id+'-options';input.setAttribute('list',suggestions.id);
        for(const candidate of (meta.candidates || []).slice(0,200)) {const option=document.createElement('option');option.value=String(candidate.value);suggestions.append(option);}
        const note=document.createElement('small');note.id=input.id+'-note';note.className=invalidFields.has(header)?'required-note':'muted';input.setAttribute('aria-describedby',note.id);
        const reason=missing.find(item=>item.field===header)?.reason || meta.reason || '';
        const candidates=(meta.candidates || []).slice(0,4).map(item=>`${item.value}（${sourceLabel(item.sourceRows)||'历史候选'}）`).join('；');
        const origin=header==='金蝶创建时间'?`${row.isNew?analysis.materialSheet:analysis.dimensionSheet}原第${row.sourceRow}行`:sourceLabel(meta.sourceRows);
        note.textContent=[!editable?'保留来源原值；需修改时请在原文件处理后重新上传。':mayBeBlank(header)?'可留空，无需确认。':meta.method==='manual'?'人工填写':'可补填；无法确定时可确认保留空白。',reason,origin,candidates?'候选：'+candidates:''].filter(Boolean).join('\n');
        input.addEventListener('change',()=>{
          if(busy||!editable)return;
          if(!Object.hasOwn(overrides,key))overrides[key]=Object.create(null);
          overrides[key][header]=input.value;delete confirmations[key];
          calculate();
        });
        wrap.append(label,input,suggestions,note);grid.append(wrap);
      }
      card.append(grid);
      const computed=document.createElement('p');computed.className='computed';
      for(const header of computedFields){
        const output=document.createElement('output');output.dataset.code=row.code;output.dataset.field=header;
        output.setAttribute('aria-label',header);output.textContent=String(displayValue(row,header));
        computed.append(header+'：',output,'　');
      }
      card.append(computed);
      if(missing.length) {
        const actions=document.createElement('div');actions.className='actions';
        const confirm=document.createElement('button');confirm.dataset.rowKey=key;
        if(unconfirmed.has(key)) {
          confirm.className='confirm-review';confirm.textContent='确认本行，保留其余空白／原值';
          confirm.dataset.blocked=String(invalidFields.size>0);confirm.disabled=busy||invalidFields.size>0;
          confirm.addEventListener('click',()=>{if(busy||invalidFields.size)return;confirmations[key]=C.reviewToken(result,row);calculate();});
        } else {
          confirm.className='reopen-review secondary';confirm.textContent='撤销本行确认';
          confirm.addEventListener('click',()=>{if(busy)return;delete confirmations[key];calculate();});
        }
        actions.append(confirm);card.append(actions);
      }
      $('reviews').append(card);
    }
    const restored=focusId&&document.getElementById(focusId);
    if(restored){restored.focus({preventScroll:true});if(selection)restored.setSelectionRange(...selection);}
  }
  function calculate() {
    result=C.resolve(analysis,overrides,confirmations);
    originalByRow=new Map(analysis.groups.flatMap(group=>group.rows.map(source=>[rowKey({code:group.code,sourceRow:source.rowNumber,isNew:false}),source])).concat(analysis.added.map(group=>[rowKey({code:group.code,sourceRow:group.rows[0].rowNumber,isNew:true}),group.rows[0]])));
    const rowsByCode=new Map();
    for(const row of result.rows){if(!rowsByCode.has(row.code))rowsByCode.set(row.code,[]);rowsByCode.get(row.code).push(row);}
    function indexMessages(messages) {
      const indexed=new Map();
      for(const item of messages)for(const row of rowsByCode.get(item.code)||[]) {
        if(item.sourceRow!=null&&item.sourceRow!==row.sourceRow||item.isNew!=null&&item.isNew!==row.isNew)continue;
        const key=rowKey(row);if(!indexed.has(key))indexed.set(key,[]);indexed.get(key).push(item);
      }
      return indexed;
    }
    pendingByRow=indexMessages(result.pendingFields||[]);invalidByRow=indexMessages(C.validateResult(analysis,result));
    showIssues();
    const fatal=result.issues.some(issue=>issue.severity==='error');
    $('result').hidden=fatal;
    if(fatal) { $('review-panel').hidden=true;$('status').textContent='请修正下方来源问题后重新上传。';controls();return; }
    const original=analysis.groups.reduce((n,group)=>n+group.rows.length,0), unique=analysis.groups.length;
    $('counts').textContent=`原商品 ${original.toLocaleString('zh-CN')} 行，全部保留；原唯一编码 ${unique.toLocaleString('zh-CN')} 个；新增 ${analysis.added.length} 个编码；完成后 ${result.rows.length.toLocaleString('zh-CN')} 行。处理日期：${analysis.asOfDate}。`;
    let auto=0,manual=0;
    for(const row of result.rows)for(const [field,meta] of Object.entries(row.fields||{})){
      const value=row.values[analysis.headers.indexOf(field)];
      if(meta.method==='manual')manual++;
      else if((row.updatedColumns||[]).includes(analysis.headers.indexOf(field))&&!computedFields.includes(field)&&field!=='金蝶创建时间'&&value!=='')auto++;
    }
    $('enrichment-counts').textContent=`自动补全 ${auto} 个字段；U/V/W公式更新 ${result.rows.length} 行${manual?`；本次填写 ${manual} 项`:''}。未能可靠确定的字段保留空白。`;
    showPreview();
    showReviews();
    $('status').textContent=result.canExport?'整理与确认已完成，可以下载。':result.unresolved?.length?`还有 ${new Set(result.unresolved.map(rowKey)).size} 行未确认，请在下方核对后下载。`:'存在异常内容，请核对下方标记字段。';
    controls();
  }
  $('review-filter').addEventListener('change',()=>{reviewPage=0;if(result)showReviews();});
  $('review-search').addEventListener('input',()=>{reviewPage=0;if(result)showReviews();});
  $('preview-search').addEventListener('input',()=>{previewPage=0;if(result)showPreview();});
  for(const [id,change] of [['preview-prev',-1],['preview-next',1]])$(id).addEventListener('click',()=>{if(!busy&&result){previewPage+=change;showPreview();}});
  for(const [id,change] of [['review-prev',-1],['review-next',1]])$(id).addEventListener('click',()=>{if(!busy&&result){reviewPage+=change;showReviews();}});
  async function readBook(bytes,zip) {
    const book=XLSX.read(bytes,{type:'array',cellFormula:true,cellNF:true,cellStyles:true,sheetStubs:true});
    const parse=xml=>new DOMParser().parseFromString(xml,'application/xml');
    const workbook=parse(await zip.file('xl/workbook.xml').async('string'));
    const relFile=zip.file('xl/_rels/workbook.xml.rels');
    if(!relFile)throw Error('工作簿缺少工作表关系');
    const rels=new Map(Array.from(parse(await relFile.async('string')).getElementsByTagNameNS('*','Relationship')).map(rel=>[rel.getAttribute('Id'),rel.getAttribute('Target')]));
    for(const sheet of workbook.getElementsByTagNameNS('*','sheet')) {
      const relationship=sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id') || sheet.getAttribute('r:id');
      const target=rels.get(relationship),data=book.Sheets[sheet.getAttribute('name')];
      if(!target || !data)continue;
      const path=new URL(target,'https://xlsx.invalid/xl/workbook.xml').pathname.slice(1),entry=zip.file(path);
      if(!entry)throw Error('工作簿缺少工作表文件');
      const xml=await entry.async('string');
      if(!/<(?:\w+:)?f(?:\s|>|\/)/.test(xml))continue;
      // SheetJS reports string formulas without a saved value as empty strings.
      for(const match of xml.matchAll(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g)) {
        if(!match[2] || !/<(?:\w+:)?f(?:\s|>|\/)/.test(match[2]) || /<(?:\w+:)?v(?:\s|>|\/)/.test(match[2]))continue;
        const address=match[1].match(/\br=["']([^"']+)["']/)?.[1];
        if(address && data[address])data[address].v=undefined;
      }
    }
    return book;
  }
  async function upload(kind) {
    const file=$(kind+'File').files[0];sources[kind]=null;invalidate();
    $(kind+'Reference').textContent=file ? file.name : `尚未上传${kind==='dimension'?'商品维度表':'物料表'}`;
    if(!file){if(sources.dimension){analysis=C.analyze(sources.dimension.book,sources.material?.book);calculate();}else $('status').textContent='请上传商品维度表，物料表可选。';return;}
    busy=true;controls();$('status').textContent='正在读取全部数据行…';
    try {
      if(!/\.xlsx$/i.test(file.name))throw Error('请上传 .xlsx 文件');
      if(file.size>60*1024*1024)throw Error('文件超过 60 MB，请缩小文件后上传');
      const bytes=await file.arrayBuffer(),zip=await JSZip.loadAsync(bytes);
      if(!zip.file('xl/workbook.xml'))throw Error('不是有效的 .xlsx 工作簿');
      const book=await readBook(bytes,zip);
      sources[kind]={bytes,book,filename:file.name};
      $(kind+'Reference').textContent=`${file.name}\n引用时间：${new Date().toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false})}`;
      if(sources.dimension) {
        analysis=C.analyze(sources.dimension.book,sources.material?.book);calculate();
      } else $('status').textContent='请继续上传商品维度表。';
    } catch(error) {sources[kind]=null;invalidate();$('status').textContent='读取失败：'+error.message;}
    finally {busy=false;controls();if(result?.rows.length){showPreview();showReviews();}}
  }
  for(const kind of ['dimension','material'])$(kind+'File').addEventListener('change',()=>upload(kind));
  $('remove-material').addEventListener('click',()=>{if(!busy){$('materialFile').value='';upload('material');}});
  $('clear').addEventListener('click',()=>{
    for(const kind of ['dimension','material']) {sources[kind]=null;$(kind+'File').value='';$(kind+'Reference').textContent=`尚未上传${kind==='dimension'?'商品维度表':'物料表'}`;}
    invalidate();$('status').textContent='请上传商品维度表，物料表可选。';
  });
  function verify(bytes) {
    const book=XLSX.read(bytes,{type:'array',cellFormula:true,cellNF:true}),sheet=book.Sheets[analysis.dimensionSheet];
    if(book.SheetNames.join('\0')!==sources.dimension.book.SheetNames.join('\0') || !sheet)throw Error('导出工作表校验未通过');
    const expectedRange=`A1:${XLSX.utils.encode_col(analysis.headers.length-1)}${analysis.headerRow+result.rows.length}`;
    if(sheet['!ref']!==expectedRange)throw Error('导出行数校验未通过');
    const codeColumn=analysis.headers.indexOf('物料编码');
    result.rows.forEach((row,index)=>{
      const r=analysis.headerRow+index;
      row.values.forEach((value,c)=>{
        const cell=sheet[XLSX.utils.encode_cell({r,c})],actual=cell?.v ?? '';
        const expectedFormula=computedFields.includes(analysis.headers[c])?row.cells[c]?.f:undefined;
        if((cell?.f||undefined)!==expectedFormula || actual!==(value ?? ''))throw Error(`导出内容校验未通过：第${r+1}行，${analysis.headers[c]}`);
      });
      const code=sheet[XLSX.utils.encode_cell({r,c:codeColumn})];
      if(code?.t!=='s' || code.v!==row.code)throw Error('导出物料编码及顺序校验未通过');
    });
  }
  $('download').addEventListener('click',async()=>{
    if(busy || !result?.canExport)return;
    busy=true;controls();$('status').textContent='正在生成并校验 Excel…';let url;
    try {
      const today=new Date(Date.now()+8*3600000).toISOString().slice(0,10);
      if(analysis.asOfDate!==today){analysis=C.analyze(sources.dimension.book,sources.material?.book,{asOfDate:today});calculate();if(!result.canExport)throw Error('重新整理后存在异常，请检查来源');}
      const bytes=await window.ProductDimensionExport(sources.dimension.bytes,analysis,result);verify(bytes);
      const name=sources.dimension.filename;
      url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
      $('status').textContent=`已生成：${name}`;
    }catch(error){$('status').textContent='导出失败：'+error.message;}
    finally{if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);busy=false;controls();if(result?.rows.length){showPreview();showReviews();}}
  });
  if(!C || !window.ProductDimensionExport || !window.XLSX || !window.JSZip){$('status').textContent='工具加载失败，请刷新页面重试。';return;}
  controls();$('status').textContent='请上传商品维度表，物料表可选。';
})();
