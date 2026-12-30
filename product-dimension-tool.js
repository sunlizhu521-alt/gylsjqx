(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = window.ProductDimensionCore, E = window.ProductDimensionEnrichment;
  const sources = {dimension:null,material:null};
  let analysis = null, result = null, busy = false, overrides = Object.create(null), confirmations = Object.create(null);
  let reviewPage = 0, pendingByRow = new Map(), invalidByRow = new Map(), originalByRow = new Map();
  const pageSize = 50;
  const rowKey = row => C.rowKey(row);
  const selected = new Set(), directFields = new Map();
  let batchRows = [], lastBatch = null, batchMessage = '';
  function controls() {
    for (const kind of ['dimension','material']) $(kind+'File').disabled = busy;
    $('clear').disabled = busy || !sources.dimension && !sources.material;
    $('download').disabled = busy || !result?.canExport;
    for(const id of ['review-filter','review-search','review-group','review-field','review-reset'])$(id).disabled=busy;
    $('remove-material').disabled=busy || !sources.material;
    $('reviews').querySelectorAll('input,button').forEach(input=>{input.disabled=busy || input.dataset.blocked==='true';});
    updateSelection();
  }
  function invalidate() {
    analysis=result=null;overrides=Object.create(null);confirmations=Object.create(null);
    directFields.clear();
    resetBatch();batchRows=[];$('batch-dialog').close();
    for(const id of ['review-group','review-field'])$(id).options.length=1;
    reviewPage=0;pendingByRow=new Map();invalidByRow=new Map();originalByRow=new Map();$('review-search').value='';
    for(const id of ['result','issue-panel','review-panel']) $(id).hidden=true;
    for(const id of ['issues','reviews']) $(id).replaceChildren();
    $('review-filter').value='pending';
    controls();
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
  function resetBatch() {
    selected.clear();lastBatch=null;batchMessage='';
  }
  function canEdit(row,header) {
    const source=originalByRow.get(rowKey(row))?.cells[analysis.headers.indexOf(header)];
    return C.EDITABLE_HEADERS.includes(header)&&(row.isNew||header!=='金蝶创建时间'&&!priceFields.includes(header)&&E.blankCell(source));
  }
  function canFill(row,field) {
    return field!=='金蝶创建时间'&&!priceFields.includes(field)&&canEdit(row,field)
      &&!Object.hasOwn(overrides[rowKey(row)]||{},field)&&E.blankCell(row.cells[analysis.headers.indexOf(field)]);
  }
  function updateSelection() {
    const boxes=[...$('reviews').querySelectorAll('.batch-row')];
    for(const box of boxes) {
      const tr=box.closest('tr');
      box.checked=selected.has(tr.dataset.rowKey);
      tr.classList.toggle('selected',box.checked);
    }
    const page=$('batch-page');
    if(page) {
      const checked=boxes.filter(box=>box.checked).length;
      page.checked=checked===boxes.length;page.indeterminate=checked>0&&!page.checked;
    }
    const invalid=[...selected].some(key=>invalidByRow.has(key));
    const fillable=batchRows.some(row=>selected.has(rowKey(row))&&pendingByRow.get(rowKey(row)).some(item=>canFill(row,item.field)));
    $('batch-count').textContent=`已选 ${selected.size} 行`;
    $('batch-all').textContent=`跨页全选待确认（${batchRows.length}）`;
    $('batch-all').disabled=busy||selected.size===batchRows.length;
    $('batch-clear').disabled=busy||!selected.size;
    $('batch-edit').disabled=busy||!fillable;
    $('batch-confirm').disabled=busy||!selected.size||invalid;
    $('batch-undo').disabled=busy||!lastBatch;
    $('batch-message').textContent=invalid?'选中行有无效内容，请先修正再确认。':selected.size
      ?fillable?'仅补未确定的空白格，保留原表和人工填写内容。':'没有可批量填写的空白格，可核对后确认保留。'
      :batchMessage||'勾选物料编码前的方框，可一次填写多个字段。';
  }
  $('batch-all').onclick=()=>{for(const row of batchRows)selected.add(rowKey(row));updateSelection();};
  $('batch-clear').onclick=()=>{selected.clear();updateSelection();};
  $('batch-undo').onclick=()=>{
    if(busy||!lastBatch)return;
    ({overrides,confirmations}=lastBatch);
    resetBatch();batchMessage='已撤销上次批量操作。';calculate();
  };
  // The toolbox grows its iframe to fit the document. Use the visible part of it for the dialog.
  function positionBatchDialog() {
    const frame=window.frameElement,dialog=$('batch-dialog');
    if(!frame||frame.hidden||!dialog.open)return;
    const top=frame.getBoundingClientRect().top;
    const header=parent.document.querySelector('.app-header')?.getBoundingClientRect().bottom||0;
    const start=Math.max(0,header-top),end=Math.min(innerHeight,parent.innerHeight-top);
    dialog.style.maxHeight=`${Math.max(240,end-start-24)}px`;
    dialog.style.marginTop=`${start+Math.max(12,(end-start-dialog.offsetHeight)/2)}px`;
  }
  if(window.frameElement) {
    const resize=()=>{
      $('reviews').style.height=`${parent.innerHeight*0.8}px`;
      positionBatchDialog();
    };
    resize();
    parent.addEventListener('resize',resize);
    parent.addEventListener('scroll',positionBatchDialog,{passive:true});
  }
  function openBatch(confirmOnly) {
    const rows=batchRows.filter(row=>selected.has(rowKey(row)));
    if(busy||!rows.length||confirmOnly&&rows.some(row=>invalidByRow.has(rowKey(row))))return;
    const dialog=$('batch-dialog'),fields=$('batch-fields'),apply=$('batch-apply');
    fields.replaceChildren();
    $('batch-title').textContent=`${confirmOnly?'批量确认保留':'批量填写'} · ${rows.length} 行`;
    const examples=rows.slice(0,3).map(row=>[row.code,displayValue(row,'SKU')].filter(Boolean).join(' / '));
    $('batch-scope').textContent=examples.join('、')+(rows.length>3?` 等 ${rows.length} 行`:'');
    $('batch-hint').textContent=confirmOnly?'将确认以下未确定项，保留现有空白和原值。请核实后再继续。'
      :'选择历史候选或直接填写，留空则跳过。原表和人工填写内容（含手动清空）保留，关联分类会重新推算。型号不同请分开填写。';
    const targets=new Map();
    for(const row of rows)for(const {field,candidates} of pendingByRow.get(rowKey(row))) {
      if(!confirmOnly&&!canFill(row,field))continue;
      if(!targets.has(field))targets.set(field,{keys:[],values:new Set()});
      const target=targets.get(field);target.keys.push(rowKey(row));
      if(!confirmOnly)for(const candidate of candidates||[])target.values.add(candidate.value);
    }
    for(const [field,target] of targets) {
      const label=document.createElement(confirmOnly?'span':'label');
      label.textContent=`${field}（${target.keys.length} 行）`;
      fields.append(label);
      if(confirmOnly)continue;
      const input=document.createElement('input'),list=document.createElement('datalist');
      list.id=`batch-options-${fields.children.length}`;
      input.dataset.field=field;input.setAttribute('list',list.id);input.autocomplete='off';
      input.placeholder=target.values.size?'选择候选或填写':'留空则跳过';
      for(const value of [...target.values].slice(0,200))list.append(new Option(value,value));
      label.append(input,list);target.input=input;
    }
    function preview() {
      const changes=new Map();
      let count=0,invalid=false;
      if(!confirmOnly)for(const [field,{input,keys}] of targets) {
        const value=input.value.trim(),error=!!value&&!E.validClassification(field,value);
        input.setAttribute('aria-invalid',String(error));
        if(error)invalid=true;
        if(!value||error)continue;
        for(const key of keys) {
          if(!changes.has(key))changes.set(key,{});
          changes.get(key)[field]=value;count++;
        }
      }
      $('batch-preview').textContent=invalid?'请修正红框内容，分类不能填纯数字，所有字段都不能填占位文字。'
        :confirmOnly?'确认后这些行将从待确认列表移出。':`将填写 ${changes.size} 行、${count} 个空白格，其余未确定项继续待确认。`;
      apply.disabled=invalid||!confirmOnly&&!count;
      return changes;
    }
    fields.oninput=preview;preview();
    apply.textContent=confirmOnly?'确认保留空白和原值':'应用填写';
    apply.onclick=()=>{
      const changes=preview();
      if(busy||apply.disabled)return;
      // Keep the previous maps intact for one-step undo. Replace only the rows edited in this batch.
      lastBatch={overrides,confirmations};
      if(confirmOnly) {
        confirmations={...confirmations};
        for(const row of rows)confirmations[rowKey(row)]=C.reviewToken(result,row,pendingByRow.get(rowKey(row)));
        batchMessage=`已确认 ${rows.length} 行，保留空白和原值。`;
      } else {
        overrides={...overrides};
        for(const [key,values] of changes)overrides[key]={...overrides[key],...values};
        batchMessage=`已批量填写 ${changes.size} 行。`;
      }
      selected.clear();dialog.close();calculate();
    };
    dialog.showModal();positionBatchDialog();
  }
  $('batch-edit').onclick=()=>openBatch(false);
  $('batch-confirm').onclick=()=>openBatch(true);
  $('batch-cancel').onclick=()=>$('batch-dialog').close();
  $('batch-dialog').onclose=()=>{
    $('batch-fields').replaceChildren();$('batch-fields').oninput=null;$('batch-apply').onclick=null;
  };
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
  const fixedColumnsObserver=new ResizeObserver(entries=>{
    const table=entries[0].target;let left=0;
    for(const [index,cell]of [...table.tHead.rows[0].cells].slice(0,4).entries()){table.style.setProperty(`--fixed-left-${index}`,`${left}px`);left+=cell.getBoundingClientRect().width;}
  });
  function setFilterOptions(id,counts) {
    const select=$(id),previous=select.value;
    select.options.length=1;
    if(previous&&!counts.has(previous))counts.set(previous,0);
    for(const [value,count] of [...counts].sort((a,b)=>b[1]-a[1]))select.add(new Option(`${value}（${count}）`,value));
    select.value=previous;
  }
  function filterRows(rows,unconfirmed) {
    const groupColumn=analysis.headers.indexOf('物料分组'),groups=new Map(),fields=new Map();
    const groupOf=row=>String(row.values[groupColumn]??'').trim()||'（未分组）';
    const query=$('review-search').value.trim().toLowerCase(),filter=$('review-filter').value;
    const searchColumns=['物料编码','SKU','领星SKU','金蝶名称'].map(h=>analysis.headers.indexOf(h));
    const group=$('review-group').value,field=$('review-field').value;
    const filtered=rows.filter(row=>{
      const key=rowKey(row),pending=pendingByRow.get(key)||[];
      if(filter==='pending'&&!unconfirmed.has(key)||filter==='reviewed'&&(!pending.length||unconfirmed.has(key)))return false;
      if(query&&!searchColumns.some(c=>String(row.values[c]??'').toLowerCase().includes(query)))return false;
      const name=groupOf(row),sameGroup=!group||name===group,sameField=!field||pending.some(item=>item.field===field);
      if(sameField)groups.set(name,(groups.get(name)||0)+1);
      if(sameGroup)for(const item of pending)fields.set(item.field,(fields.get(item.field)||0)+1);
      return sameGroup&&sameField;
    });
    setFilterOptions('review-group',groups);setFilterOptions('review-field',fields);
    return filtered;
  }
  function showReviews() {
    const scrollLeft=$('reviews').scrollLeft,scrollTop=$('reviews').scrollTop;
    const focused=document.activeElement?.closest('#reviews input[data-field]'),focusId=focused?.id;
    const selection=focused ? [focused.selectionStart,focused.selectionEnd] : null;
    fixedColumnsObserver.disconnect();$('reviews').replaceChildren();
    const rows=result.rows,pending=result.pendingFields || [];
    const rowIndices=new Map(rows.map((row,index)=>[rowKey(row),index]));
    const unconfirmed=new Set((result.unresolved||[]).map(rowKey));
    $('review-panel').hidden=!rows.length;
    $('pending-counts').textContent=pending.length ? `未确定字段共 ${pendingByRow.size} 行、${pending.length} 项；还有 ${unconfirmed.size} 行未确认。请查看现有信息后补填，或确认保留空白／原值；全部处理后允许下载。` : '没有未确定字段。';
    if(result.linkedFields)$('pending-counts').textContent+=` 同款自动带入 ${result.linkedLines} 行、${result.linkedFields} 项。`;
    if(result.linkConflicts.length)$('pending-counts').textContent+=` 部分同款的${result.linkConflicts.join('、')}存在冲突，相关字段已暂停带入，请单独核对。`;
    const filtered=filterRows(rows,unconfirmed);
    batchRows=filtered.filter(row=>unconfirmed.has(rowKey(row)));
    const page=paginate(filtered,reviewPage,'review-prev','review-next','review-page');reviewPage=page.page;
    const visible=page.rows;
    if(!visible.length){const p=document.createElement('p');p.className='muted';p.textContent=$('review-search').value||$('review-group').value||$('review-field').value?'没有符合当前条件的商品，可清除筛选后继续。':'当前列表为空，可切换到“全部商品”查看。';$('reviews').append(p);}
    const t=document.createElement('table'),head=t.createTHead().insertRow(),body=t.createTBody();
    t.setAttribute('aria-label','未确定字段确认');
    for(const header of [...analysis.headers,'确认处理']){const th=document.createElement('th');th.scope='col';th.textContent=header;head.append(th);}
    const codeColumn=analysis.headers.indexOf('物料编码');
    const pageKeys=visible.map(rowKey).filter(key=>unconfirmed.has(key));
    if(pageKeys.length) {
      const box=document.createElement('input');box.type='checkbox';box.id='batch-page';
      box.title='选中本页待确认行';box.setAttribute('aria-label',box.title);
      box.onchange=()=>{for(const key of pageKeys)box.checked?selected.add(key):selected.delete(key);updateSelection();};
      head.cells[codeColumn].prepend(box);
    }
    if(visible.length)$('reviews').append(t);
    for(const row of visible) {
      const missing=pendingByRow.get(rowKey(row))||[],missingFields=new Set(missing.map(item=>item.field)),invalidFields=new Set((invalidByRow.get(rowKey(row))||[]).map(item=>item.field));
      const key=rowKey(row),original=originalByRow.get(key),manual=overrides[key]||{};
      const card=body.insertRow();card.className='review';card.dataset.code=row.code;card.dataset.rowKey=key;
      const mayBeBlank=header=>optionalBlankFields.includes(header)||header==='型号'&&C.modelMayBeBlank(row.values,analysis.headers);
      for(const header of analysis.headers) {
        const cell=card.insertCell(),fieldIndex=C.EDITABLE_HEADERS.indexOf(header);
        if(computedFields.includes(header)){
          const output=document.createElement('output');output.dataset.code=row.code;output.dataset.field=header;
          output.setAttribute('aria-label',header);output.textContent=String(displayValue(row,header));cell.append(output);continue;
        }
        const editable=canEdit(row,header);
        if(fieldIndex<0||!editable&&!missingFields.has(header)){cell.textContent=displayValue(row,header);continue;}
        if(missingFields.has(header))cell.classList.add('pending-field');
        const meta=row.fields?.[header] || {},wrap=document.createElement('div');wrap.className='editor-field';
        const input=document.createElement('input');
        input.type='text';input.id=`edit-${rowIndices.get(rowKey(row))}-${fieldIndex}`;input.dataset.code=row.code;input.dataset.field=header;
        let shown=displayValue(row,header);
        if(header==='金蝶创建时间'&&missingFields.has(header)){
          const raw=original?.values[analysis.headers.indexOf(header)];
          shown=typeof raw==='number'?XLSX.SSF.format('yyyy-mm-dd',raw,{date1904:analysis.date1904}):raw??shown;
        }
        input.autocomplete='off';input.value=String(Object.hasOwn(manual,header)&&!(header==='金蝶创建时间'&&String(manual[header]??'').trim()==='')?manual[header]:shown);input.setAttribute('aria-invalid',String(invalidFields.has(header)));input.readOnly=!editable;
        if(priceFields.includes(header))input.inputMode='decimal';
        input.setAttribute('aria-label',`${row.code} 第${row.sourceRow}行 ${header}`);
        input.placeholder=editable?'直接填写':'';
        const suggestions=document.createElement('datalist');suggestions.id=input.id+'-options';input.setAttribute('list',suggestions.id);
        for(const candidate of (meta.candidates || []).slice(0,200)) {const option=document.createElement('option');option.value=String(candidate.value);suggestions.append(option);}
        const note=document.createElement('small');note.id=input.id+'-note';note.className=invalidFields.has(header)?'required-note':'muted';input.setAttribute('aria-describedby',note.id);
        const reason=missing.find(item=>item.field===header)?.reason || meta.reason || '';
        const candidates=(meta.candidates || []).slice(0,4).map(item=>`${item.value}（${sourceLabel(item.sourceRows)||'历史候选'}）`).join('；');
        const origin=header==='金蝶创建时间'?`${row.isNew?analysis.materialSheet:analysis.dimensionSheet}原第${row.sourceRow}行`:sourceLabel(meta.sourceRows);
        note.textContent=[!editable?'保留来源原值；需修改时请在原文件处理后重新上传。':mayBeBlank(header)?'可留空，无需确认。':meta.method==='manual'?'人工填写':'可补填；无法确定时可确认保留空白。',reason,origin,candidates?'候选：'+candidates:''].filter(Boolean).join('\n');
        input.addEventListener('change',()=>{
          if(busy||!editable)return;
          resetBatch();
          if(!Object.hasOwn(overrides,key))overrides[key]=Object.create(null);
          overrides[key][header]=input.value;delete confirmations[key];
          if(E.CLASS_FIELDS.includes(header)) {
            if(!directFields.has(key))directFields.set(key,new Set());
            directFields.get(key).add(header);
          }
          calculate();
        });
        const details=document.createElement('details'),summary=document.createElement('summary');
        summary.textContent=invalidFields.has(header)?'需要修正':missingFields.has(header)?'未确定原因／候选':'填写依据';
        if(meta.method==='linked-class'){summary.textContent='同款自动带入';summary.className='linked-class';}
        details.append(summary,note);wrap.append(input,suggestions,details);cell.append(wrap);
      }
      if(unconfirmed.has(key)) {
        const box=document.createElement('input');box.type='checkbox';box.className='batch-row';box.value=row.code;
        box.setAttribute('aria-label',`选择 ${row.code} 第${row.sourceRow}行`);
        box.onchange=()=>{box.checked?selected.add(key):selected.delete(key);updateSelection();};
        card.cells[codeColumn].prepend(box);
      }
      const actionCell=card.insertCell();actionCell.className='review-actions';
      const state=document.createElement('p');state.textContent=missing.length?`${unconfirmed.has(key)?'待确认':'已确认保留'} ${missing.length} 项`:C.afterSalesPart(row.values,analysis.headers)?'售后配件，自动处理，无需确认':'已补全';actionCell.append(state);
      const provenance=document.createElement('small');provenance.className='muted';
      provenance.textContent=row.isNew?`${sources.material.filename} / ${analysis.materialSheet} 第${row.sourceRow}行`:`${sources.dimension.filename} / ${analysis.dimensionSheet} 第${row.sourceRow}行`;
      if(missing.length) {
        const actions=document.createElement('div');actions.className='actions';
        const confirm=document.createElement('button');confirm.dataset.rowKey=key;
        if(unconfirmed.has(key)) {
          confirm.className='confirm-review';confirm.textContent='确认本行，保留其余空白／原值';
          confirm.dataset.blocked=String(invalidFields.size>0);confirm.disabled=busy||invalidFields.size>0;
          confirm.addEventListener('click',()=>{if(busy||invalidFields.size)return;resetBatch();confirmations[key]=C.reviewToken(result,row,missing);calculate();});
        } else {
          confirm.className='reopen-review secondary';confirm.textContent='撤销本行确认';
          confirm.addEventListener('click',()=>{if(busy)return;resetBatch();delete confirmations[key];calculate();});
        }
        actions.append(confirm);actionCell.append(actions);
      }
      actionCell.append(provenance);
    }
    if(visible.length)fixedColumnsObserver.observe(t);
    updateSelection();
    $('reviews').scrollLeft=scrollLeft;$('reviews').scrollTop=scrollTop;
    const restored=focusId&&document.getElementById(focusId);
    if(restored){restored.focus({preventScroll:true});if(selection)restored.setSelectionRange(...selection);}
  }
  function calculate() {
    result=C.resolve(analysis,overrides,confirmations,directFields);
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
    const accessories=result.rows.filter(row=>C.afterSalesPart(row.values,analysis.headers)&&!pendingByRow.has(rowKey(row))).length;
    $('enrichment-counts').textContent=`售后配件自动处理 ${accessories} 行，无需确认；自动补全 ${auto} 个字段；U/V/W公式更新 ${result.rows.length} 行${manual?`；本次填写 ${manual} 项`:''}。未能可靠确定的字段保留空白。`;
    showReviews();
    $('status').textContent=result.canExport?'整理与确认已完成，可以下载。':result.unresolved?.length?`还有 ${new Set(result.unresolved.map(rowKey)).size} 行未确认，请在下方核对后下载。`:'存在异常内容，请核对下方标记字段。';
    controls();
  }
  function filterChanged() {
    reviewPage=0;selected.clear();batchMessage='';$('reviews').scrollTop=0;
    if(result)showReviews();
  }
  for(const id of ['review-filter','review-group','review-field'])$(id).addEventListener('change',filterChanged);
  $('review-search').addEventListener('input',filterChanged);
  $('review-reset').onclick=()=>{
    for(const id of ['review-search','review-group','review-field'])$(id).value='';
    filterChanged();
  };
  for(const [id,change] of [['review-prev',-1],['review-next',1]])$(id).addEventListener('click',()=>{if(!busy&&result){reviewPage+=change;$('reviews').scrollTop=0;showReviews();}});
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
    finally {busy=false;controls();if(result?.rows.length){showReviews();}}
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
    finally{if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);busy=false;controls();if(result?.rows.length){showReviews();}}
  });
  if(!C || !window.ProductDimensionExport || !window.XLSX || !window.JSZip){$('status').textContent='工具加载失败，请刷新页面重试。';return;}
  controls();$('status').textContent='请上传商品维度表，物料表可选。';
})();
