(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const requiredKinds = ['ledger', 'applications', 'negotiated', 'oa'];
  const directoryKind = 'supplierDirectory';
  const directoryInput = $('supplierDirectoryFile'), directoryInfo = $('supplierDirectoryInfo');
  const directoryCache = window.PaymentCache?.create('gylsjqx-funds-files');
  let directoryBusy = true, directoryCached = false;
  const inputs = {}, revisions = {}, decisions = {}, dateDrafts = {};
  let result = null, preparedBlob = null, busy = false;
  let sourceRevision = 0, resultRevision = -1;
  const memoryVersions = {};
  const dateHistoryKey = 'gylsjqx-funds-payment-date-history-v1';
  let dateHistoryMemory = {};
  function historyWarning(message) {
    $('dateHistoryStatus').textContent=message;$('dateHistoryStatus').hidden=!message;
  }
  function readDateHistory() {
    try {
      const saved=JSON.parse(localStorage.getItem(dateHistoryKey)||'{}');
      if(!saved||typeof saved!=='object'||Array.isArray(saved))throw Error('invalid history');
      const combined={...saved};
      for(const [key,entry] of Object.entries(dateHistoryMemory))if(!saved[key]||Date.parse(entry.confirmedAt)>Date.parse(saved[key].confirmedAt))combined[key]=entry;
      return combined;
    } catch (_) {
      historyWarning('浏览器未能读取付款日期历史，本次仍可手工确认日期。');return dateHistoryMemory;
    }
  }
  function rememberDate(issue,paymentDate) {
    if(!issue.historyKey)return;
    const saved={...readDateHistory(),[issue.historyKey]:{paymentDate,confirmedAt:new Date().toISOString()}};
    dateHistoryMemory=saved;
    try {localStorage.setItem(dateHistoryKey,JSON.stringify(saved));historyWarning('');}
    catch (_) {historyWarning('本次日期已确认，但浏览器未能保存历史；刷新后需要重新填写。');}
  }
  const dateNow = () => new Intl.DateTimeFormat('sv-SE', {timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
  const formatReferenceTime = date => new Intl.DateTimeFormat('zh-CN', {timeZone:'Asia/Shanghai',dateStyle:'short',timeStyle:'medium'}).format(date);
  function nextDownload() {
    const date = dateNow();
    let versions;
    try { versions = JSON.parse(localStorage.getItem('funds-export-versions') || '{}'); } catch (_) { versions = {}; }
    const previous = Math.max(Number(versions?.[date]) || 0, memoryVersions[date] || 0);
    const version = Number.isSafeInteger(previous) && previous >= 0 ? previous + 1 : 1;
    return {date, version, name:`付款节奏跟进-${date}-V${version}.xlsx`};
  }
  function rememberDownload({date, version}) {
    memoryVersions[date] = version;
    try {
      const versions = JSON.parse(localStorage.getItem('funds-export-versions') || '{}');
      localStorage.setItem('funds-export-versions', JSON.stringify({...versions,[date]:version}));
      return true;
    } catch (_) { return false; }
  }
  function pending() { return result ? result.issues.filter(issue => !issue.resolved).length : 0; }
  function currentSources() {
    return !directoryBusy && inputs[directoryKind]?.file === directoryInput.files[0] &&
      requiredKinds.every(kind => inputs[kind] && inputs[kind].file === $(kind+'File').files[0]);
  }
  function sameBytes(left, right) {
    const a = new Uint8Array(left), b = new Uint8Array(right);
    if (a.length !== b.length) return false;
    for (let i=0;i<a.length;i++) if (a[i] !== b[i]) return false;
    return true;
  }
  async function verifySources() {
    const revision = sourceRevision;
    $('status').textContent = '正在核对本次选择的源文件…';
    for (const kind of [...requiredKinds, directoryKind]) {
      const source = inputs[kind];
      if (!source || source.fromCache) continue;
      let latest;
      // Some browsers reject a read after an external save instead of returning new bytes.
      try { latest = await source.file.arrayBuffer(); } catch (_) { latest = null; }
      if (revision !== sourceRevision) return false;
      if (!currentSources()) {
        invalidate(); $('status').textContent = '来源文件已更换，请按最新上传版本重新整理。'; return false;
      }
      if (latest && sameBytes(source.bytes,latest)) continue;
      const input = $(kind+'File'), info = $(kind+'Info');
      // Allow reselecting the same path. The mismatch also blocks a stale optional directory until replaced or removed.
      input.value = '';
      if (kind === 'negotiated') $('negotiatedSheet').replaceChildren(new Option('请重新上传',''));
      invalidate();
      const reason = latest ? '内容已变化' : '无法重新读取，可能已修改、移动或删除';
      info.classList.add('file-error');
      info.textContent = $('status').textContent = input.labels[0].textContent+'「'+source.name+'」'+reason+'。请重新选择最新文件后再整理。';
      return false;
    }
    return true;
  }
  function controls() {
    for (const kind of requiredKinds) $(kind+'File').disabled = busy;
    directoryInput.disabled = busy || directoryBusy;
    $('removeSupplierDirectory').disabled = directoryInput.disabled ||
      !(directoryInput.files.length || inputs[directoryKind] || directoryCached);
    $('negotiatedSheet').disabled = busy || !inputs.negotiated;
    $('analyze').disabled = busy || !currentSources() || !$('negotiatedSheet').value;
    $('download').disabled = busy || !result || !preparedBlob || pending() > 0;
    $('onlyPending').disabled = busy;
    if(result)$('stats').textContent=$('stats').textContent.replace(/待处理 \d+ 项/,'待处理 '+pending()+' 项');
    document.querySelectorAll('[data-decision]').forEach(select => { select.disabled = busy; });
    $('filenameHint').textContent = nextDownload().name;
  }
  function invalidate() {
    sourceRevision++; resultRevision = -1;
    result = null; preparedBlob = null;
    $('sourceVersion').textContent = '';
    for (const id of Object.keys(decisions)) delete decisions[id];
    for (const id of Object.keys(dateDrafts)) delete dateDrafts[id];
    for (const id of ['results','negotiatedPreviewSection','negotiatedSummaryPreviewSection','normalPreviewSection','reviewPreviewSection','progressPreviewSection','totalValidationPreviewSection']) $(id).hidden = true;
    for (const id of ['issueList','normalPreview','negotiatedPreview','negotiatedSummaryPreview','reviewPreview','progressPreview','totalValidationPreview']) $(id).replaceChildren();
    controls();
  }
  function valueText(cell, date1904=false) {
    if (cell == null) return '';
    if (typeof cell !== 'object') return String(cell);
    if (cell.t === 'e') return cell.w || '源单元格错误';
    if (cell.v == null) return cell.f ? '公式结果待核对' : '';
    try { return cell.z ? XLSX.SSF.format(cell.z, cell.v,{date1904}) : String(cell.v); } catch (_) { return String(cell.v); }
  }
  function preview(id, headers, rows, date1904=false, exported=false) {
    const table = document.createElement('table'), head = table.createTHead().insertRow(), body = table.createTBody();
    const bands=id==='negotiatedPreview'?(result?.negotiated.headerBands||[]).flatMap(band=>{
      const columns=result.negotiated.columnOrder.flatMap((source,c)=>source>=band.startCol&&source<=band.endCol?[c]:[]),parts=[];
      for(const c of columns){const last=parts.at(-1);if(last&&c===last.endCol+1)last.endCol=c;else parts.push({...band,startCol:c,endCol:c});}
      return parts;
    }):[],lowerHead=bands.length?table.tHead.insertRow():null;
    if(lowerHead)table.classList.add('month-header-preview');
    const appliedRows = new Set(result?.highlights?.normalRows || []), appliedCells = new Set(result?.highlights?.negotiatedCells || []), paidCells = new Set(result?.highlights?.negotiatedPaidCells || []);
    const manualBatchCells = new Set(result?.manualBatchCells || []);
    const singleLineHeaders=['流程编号','付款自然周','申请付款的日期','合同编号',...(id==='progressPreview'?['对公付款OA号','申请日期','应付时间']:[]),...(id==='normalPreview'?['对公付款0A流程号','应付时间','预估时间','开票时间','OA合同编号']:[]),...(id==='negotiatedSummaryPreview'?['对公付款0A流程号']:[])];
    const hiddenColumns=headers.map(title=>id==='normalPreview'&&FundsCore.NORMAL_HIDDEN_HEADERS.includes(title));
    const flowColumn=headers.map(title=>singleLineHeaders.includes(String(title).normalize('NFKC').replace(/\s+/g,'')));
    for (const [i,title] of headers.entries()) {
      const th=document.createElement('th'),band=bands.find(b=>i>=b.startCol&&i<=b.endCol);th.textContent=title;th.hidden=hiddenColumns[i];if(flowColumn[i])th.className='flow-code';
      if(band){if(i===band.startCol){const month=document.createElement('th');month.textContent=band.label;month.colSpan=band.endCol-band.startCol+1;head.append(month);}lowerHead.append(th);}
      else{if(lowerHead)th.rowSpan=2;head.append(th);}
    }
    for (const [r,row] of rows.slice(0,100).entries()) {
      const tr = body.insertRow();
      for (let i=0;i<headers.length;i++){
        const td=tr.insertCell(),text=valueText(row[i],date1904);td.hidden=hiddenColumns[i];td.textContent=id!=='negotiatedPreview'&&flowColumn[i]?text.replace(/\r\n|[\r\n]/g,'；'):text;if(flowColumn[i])td.className='flow-code';if(headers[i]==='谈判明细')td.className='batch-detail';if(id==='reviewPreview'&&(headers[i]==='核对说明'||headers[i].startsWith('核对说明（续')))td.className='review-detail';
        const address=id==='negotiatedPreview'?XLSX.utils.encode_cell({r:r+result.negotiated.headerRow+1,c:result.negotiated.columnOrder[i]}):'';
        const manualBatch=id==='negotiatedPreview'&&manualBatchCells.has(address);
        const applied=id==='normalPreview'?appliedRows.has(r+2):id==='negotiatedPreview'&&!manualBatch&&appliedCells.has(address);
        if(id==='progressPreview'&&headers[i]==='是否已付款'&&row[i]?.v==='已付款'){td.classList.add('funds-applied');td.title=result?.progressEvidence?.[r]||(String(row[headers.indexOf('当前节点')]?.v??'').replace(/\s+/g,'')==='办理人执行'?'OA当前节点：办理人执行':'OA流程状态：归档');}
        if(applied){td.classList.add(id==='negotiatedPreview'&&!paidCells.has(address)?'funds-requested':'funds-applied');td.title='已匹配本次付款申请';}
        if(id==='negotiatedPreview'){
          const exportedColor=exported&&row[i]?.s?.fgColor?.rgb;
          if(typeof exportedColor==='string'&&/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(exportedColor))td.style.backgroundColor='#'+exportedColor.slice(-6);
          if(manualBatch){
            const source=inputs.negotiated?.book.Sheets[result.negotiated.sheetName]?.[address]||row[i],color=source?.s?.fgColor?.rgb;
            if(typeof color==='string'&&/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(color))td.style.backgroundColor='#'+color.slice(-6);
            td.title=(source?.c||[]).map(note=>note.t||'').join('\n');
            continue;
          }
          const lines=result.batchComments?.[address]||[result.applicationComments?.[address]].filter(Boolean);
          const original=(row[i]?.c||[]).map(note=>note.t||'').join('\n');
          // Updated tool lines share one preview with the preserved manual note.
          const prefixes=lines.map(line=>line.slice(0,line.indexOf('：')+1));
          const manual=original.split(/\r\n|[\r\n]/).filter(line=>!prefixes.some(prefix=>line.startsWith(prefix))&&!(prefixes.includes('申请日期（付款节奏跟进）：')&&line.startsWith('申请日期（资金整理）：'))).join('\n').trim();
          const note=[manual,...lines].filter(Boolean).join('\n');if(note)td.title=note;
        }
      }
    }
    $(id).replaceChildren(table);
  }
  function showIssues() {
    const list = $('issueList'), scroll = list.scrollTop, fragment = document.createDocumentFragment();
    const issues = result.issues.filter(issue => !$('onlyPending').checked || !issue.resolved);
    const history=issues.some(issue=>issue.inputType==='date')?readDateHistory():{};
    for (const issue of issues) {
      const card = document.createElement('div'); card.className = 'issue'+(issue.resolved?' resolved':''); card.dataset.issueId = issue.id;
      const heading = document.createElement('h3'); heading.textContent = (issue.resolved?'已确认 · ':'') + (issue.targetLabel || '记录核对');
      const message = document.createElement('p'); message.textContent = issue.message;
      const source = document.createElement('p'); source.className = 'issue-source';
      source.textContent = [issue.source?.file, issue.source?.sheet, issue.source?.row ? '第 '+issue.source.row+' 行' : ''].filter(Boolean).join(' / ');
      if (issue.inputType === 'date') {
        const label=document.createElement('label'),input=document.createElement('input'),confirm=document.createElement('button');
        label.textContent='补填付款日期';input.type='date';input.required=true;input.min='1900-01-01';input.max='9999-12-31';input.dataset.decision=issue.id;
        input.setAttribute('aria-label',(issue.targetLabel||'')+' 补填付款日期');input.value=dateDrafts[issue.id]??decisions[issue.id]?.[0]??'';
        confirm.type='button';confirm.textContent='确认付款日期';confirm.dataset.decision=issue.id;
        const edit=()=>{
          dateDrafts[issue.id]=input.value;delete decisions[issue.id];issue.resolved=false;issue.selected=[];preparedBlob=null;
          card.classList.remove('resolved');heading.textContent=issue.targetLabel||'记录核对';$('pendingCount').textContent=pending();
          $('status').textContent='付款日期已修改，请点击“确认付款日期”后再下载。';controls();
        };
        input.addEventListener('input',edit);
        const accept=()=>{
          if(!input.reportValidity()||!FundsCore.parsePaymentDate(input.value))return;
          if(!currentSources()){invalidate();$('status').textContent='来源文件已更换，请重新上传并整理。';return;}
          decisions[issue.id]=[input.value];analyze(true,{issue,date:input.value});
        };
        confirm.addEventListener('click',accept);
        const month=document.createElement('strong');
        month.textContent='台账所属月份：'+issue.ledgerMonth;
        const match=document.createElement('p');match.className='issue-source';
        match.textContent=issue.historyKey?'历史匹配：同供应商、同币种、同申请付款金额、同所属月份。':issue.missingHistoryFields.join('、')+'缺失或无效，本次可确认日期，但无法保存历史匹配。';
        card.append(heading,month,message,source,match);
        const previous=history[issue.historyKey];
        if(previous&&FundsCore.parsePaymentDate(previous.paymentDate)&&typeof previous.confirmedAt==='string'&&Number.isFinite(Date.parse(previous.confirmedAt))){
          const note=document.createElement('p'),reuse=document.createElement('button'),replace=document.createElement('button');
          const stamp=new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'}).format(new Date(previous.confirmedAt));
          note.textContent='上次确认的付款日期：'+previous.paymentDate+'；确认时间：'+stamp+'（北京时间）。是否沿用？';
          reuse.type=replace.type='button';reuse.dataset.decision=replace.dataset.decision=issue.id;
          reuse.textContent='沿用上次付款日期';replace.textContent='重新填写';
          reuse.addEventListener('click',()=>{input.value=previous.paymentDate;dateDrafts[issue.id]=input.value;accept();});
          replace.addEventListener('click',()=>{input.value='';edit();input.focus();});
          const actions=document.createElement('div');actions.className='actions';actions.append(reuse,replace);card.append(note,actions);
        }
        label.append(input);card.append(label,confirm);fragment.append(card);continue;
      }
      const label = document.createElement('label'), select = document.createElement('select');
      label.textContent = issue.multiple ? '选择处理方式或多笔匹配记录' : '选择处理方式';
      select.dataset.decision = issue.id; select.multiple = Boolean(issue.multiple);
      select.setAttribute('aria-label', (issue.targetLabel || '') + ' ' + issue.message);
      if (!issue.multiple) select.add(new Option('请选择核对结果',''));
      else select.size = Math.min(6,Math.max(3,issue.choices.length));
      for (const choice of issue.choices) {
        // Terms keep compact labels; their ledger sources are in the issue message.
        const label = issue.kind !== 'payment-terms' && issue.source?.file && !choice.value.startsWith('match:') ? issue.source.file + '：' + choice.label : choice.label;
        const option = new Option(label,choice.value);
        option.title = label;
        option.selected = (decisions[issue.id] || []).includes(choice.value);
        select.add(option);
      }
      select.addEventListener('change', () => {
        decisions[issue.id] = [...select.selectedOptions].map(option=>option.value).filter(Boolean);
        analyze(true);
      });
      label.append(select); card.append(heading,message,source,label); fragment.append(card);
    }
    if (!issues.length) { const p = document.createElement('p'); p.textContent = '没有待核对项，可以检查预览后下载。'; fragment.append(p); }
    list.replaceChildren(fragment); list.scrollTop = scroll;
  }
  async function analyze(review=false,confirmedDate) {
    if (busy) return;
    if (!currentSources()) { invalidate(); $('status').textContent = '来源版本不一致或文件尚未读取完成，请重新选择最新文件后整理。'; return; }
    const revision = sourceRevision;
    preparedBlob = null; busy = true; controls();
    try {
      if (!await verifySources()) return;
      const source = {...inputs, negotiated:{...inputs.negotiated,sheetName:$('negotiatedSheet').value}};
      result = FundsCore.build(source,decisions);
      if (confirmedDate) rememberDate(confirmedDate.issue,confirmedDate.date);
      resultRevision = revision;
      $('results').hidden = false;
      $('sourceVersion').textContent = '本次谈判来源：'+source.negotiated.name+' / '+source.negotiated.sheetName;
      $('pendingCount').textContent = pending();
      const {usdNormalRows,usdNegotiatedRows}=result.stats;
      $('usdNotice').hidden=!(usdNormalRows||usdNegotiatedRows);
      $('usdNotice').textContent=`$ 表示美元（USD）。正常付款 ${usdNormalRows} 条，谈判付款 ${usdNegotiatedRows} 条。金额按原币保留，未折算人民币。`;
      $('stats').textContent = `谈判付款 ${result.stats.negotiatedRows} 条；正常付款 ${result.normalRows.length} 条；流程编号已填写 ${result.stats.oaMatched} 条；付款申请核对表 ${result.reviewRows.length} 条；付款进度 ${result.progressRows.length} 条；待处理 ${pending()} 项。`;
      $('classificationSummary').textContent = `资金台账 ${result.stats.ledgerRows} 条：${result.stats.negotiatedLedgerRows} 条“是否谈判付款”为“是”，${result.normalRows.length} 条“否或空白”纳入正常付款（含未提交OA），${result.stats.excludedNormalRows} 条 OA 字段异常暂未纳入，${result.stats.unclassifiedLedgerRows} 条分类缺失或异常待核对。`;
      showIssues();
      const summaryHeaders=result.negotiatedSummaryHeaders||FundsCore.NEGOTIATED_SUMMARY_HEADERS,summaryRows=result.negotiatedSummaryRows||[];
      preview('negotiatedSummaryPreview',summaryHeaders,summaryRows);
      preview('normalPreview',result.normalHeaders,result.normalRows);
      const order=result.negotiated.columnOrder,negotiatedHeaders=order.map(c=>result.negotiated.headers[c]);
      preview('negotiatedPreview',negotiatedHeaders,result.negotiated.rows.map(row=>order.map(c=>row[c])),Boolean(inputs.negotiated.book.Workbook?.WBProps?.date1904));
      preview('reviewPreview',result.reviewHeaders,result.reviewRows.map(row=>row.map((cell,i)=>result.reviewHeaders[i]==='核对说明'?{...cell,v:FundsCore.formatReviewText(cell.v)}:cell)));
      preview('progressPreview',result.progressHeaders,result.progressRows);
      preview('totalValidationPreview',result.totalValidation.headers,result.totalValidation.rows);
      const totals=result.totalValidation.stats;
      $('totalValidationStats').textContent=`核对 ${totals.total} 条；已排除“不支付” ${totals.excludedNotPay} 条；一致 ${totals.consistent} 条；不一致 ${totals.inconsistent} 条；待核对 ${totals.unverified} 条。差异不自动修改原金额，也不单独阻止下载。`;
      $('totalValidationPreviewSection').hidden = false;
      $('progressPreviewSection').hidden = false;
      $('negotiatedPreviewSection').hidden = false; $('negotiatedSummaryPreviewSection').hidden = false; $('normalPreviewSection').hidden = false; $('reviewPreviewSection').hidden = false;
      $('status').textContent = pending() ? `已完成整理，请处理下方 ${pending()} 项核对。` : '核对已完成，正在验证导出结果…';
      if (!pending()) {
        controls();
        const blob = await FundsExport(inputs.negotiated.bytes,result);
        if (revision !== sourceRevision) return;
        if (!currentSources()) { invalidate(); $('status').textContent = '来源文件已更换，请重新选择最新文件后整理。'; return; }
        if (FundsExport.lastWarnings?.length) throw Error('以下公式无法完成结果校验，请调整源公式后重新上传：'+FundsExport.lastWarnings.join('；'));
        const bytes = await blob.arrayBuffer();
        if (revision !== sourceRevision) return;
        if (!currentSources()) { invalidate(); $('status').textContent = '来源文件已更换，请重新选择最新文件后整理。'; return; }
        const saved = XLSX.read(bytes,{type:'array',cellNF:true,cellStyles:true});
        const expectedSheets=FundsCore.outputSheetPlan(inputs.negotiated.book.SheetNames,result.negotiated.sheetName).map(item=>item.name);
        if (saved.SheetNames.join('|') !== expectedSheets.join('|')) throw Error('导出工作表检查未通过，原工作表未完整保留');
        const reviewSheet=saved.Sheets['付款申请核对'],reviewEnd=XLSX.utils.decode_range(reviewSheet['!ref']).e;
        if(reviewEnd.c>=result.reviewHeaders.length){
          const reviewHeaders=Array.from({length:reviewEnd.c+1},(_,c)=>reviewSheet[XLSX.utils.encode_cell({r:0,c})].v);
          const reviewRows=result.reviewRows.slice(0,100).map((_,i)=>reviewHeaders.map((_,c)=>reviewSheet[XLSX.utils.encode_cell({r:i+1,c})]));
          preview('reviewPreview',reviewHeaders,reviewRows,Boolean(saved.Workbook?.WBProps?.date1904));
        }
        const summary=saved.Sheets['谈判付款付款表付款节奏'],summaryRange=XLSX.utils.decode_range(summary['!ref']);
        if(summaryRange.e.c!==summaryHeaders.length-1||summaryRange.e.r!==summaryRows.length||summaryHeaders.some((h,c)=>summary[XLSX.utils.encode_cell({r:0,c})]?.v!==h))throw Error('谈判付款付款表付款节奏表头或记录数量检查未通过');
        const exportedSummaryRows=summaryRows.map((_,r)=>summaryHeaders.map((_,c)=>summary[XLSX.utils.encode_cell({r:r+1,c})]));
        preview('negotiatedSummaryPreview',summaryHeaders,exportedSummaryRows,Boolean(saved.Workbook?.WBProps?.date1904));
        const progress=saved.Sheets['付款进度整理'],progressRange=XLSX.utils.decode_range(progress['!ref']);
        if(progressRange.e.c!==result.progressHeaders.length-1||result.progressHeaders.some((h,c)=>progress[XLSX.utils.encode_cell({r:0,c})]?.v!==h))throw Error('付款进度表头检查未通过');
        const progressRows=result.progressRows.map((_,r)=>result.progressHeaders.map((_,c)=>progress[XLSX.utils.encode_cell({r:r+1,c})]));
        if(progressRange.e.r!==result.progressRows.length)throw Error('付款进度记录数量检查未通过');
        preview('progressPreview',result.progressHeaders,progressRows,Boolean(saved.Workbook?.WBProps?.date1904));
        if(saved.Sheets['总额校验核对'])throw Error('下载文件不应包含总额校验核对工作表');
        const sheet = saved.Sheets['谈判付款'];
        const exportedHeaderRow=result.negotiated.headerRow;
        const rows = result.negotiated.rows.map((_,index)=>result.negotiated.headers.map((_,col)=>sheet[XLSX.utils.encode_cell({r:index+exportedHeaderRow+1,c:col})]));
        preview('negotiatedPreview',negotiatedHeaders,rows,Boolean(saved.Workbook?.WBProps?.date1904),true);
        preparedBlob = blob;
        $('status').textContent = '核对及导出检查已完成，预览与下载使用同一份结果。';
      }
    } catch (e) {
      if (revision !== sourceRevision) return;
      result = null; $('results').hidden = true;
      for (const id of ['normalPreviewSection','negotiatedPreviewSection','negotiatedSummaryPreviewSection','reviewPreviewSection','progressPreviewSection','totalValidationPreviewSection']) $(id).hidden = true;
      $('status').textContent = (review?'核对失败：':'整理失败：') + e.message;
    } finally { busy = false; controls(); }
  }
  function readWorkbook(bytes) {
    const book = XLSX.read(bytes,{type:'array',cellStyles:true,cellNF:true,cellDates:false});
    if (!book.SheetNames.length) throw Error('文件没有工作表');
    return book;
  }

  function directorySource(entry) {
    if (typeof entry.name !== 'string' || !/\.xlsx?$/i.test(entry.name)) throw Error('供应商名录请使用 .xlsx 或 .xls 文件');
    if (!(entry.bytes instanceof ArrayBuffer) || !entry.bytes.byteLength || entry.bytes.byteLength > 50*1024*1024) {
      throw Error('名录须为非空且不超过 50 MB 的 Excel 文件');
    }
    const book = readWorkbook(entry.bytes);
    FundsCore.supplierDirectoryTable({book, name:entry.name});
    return {book, name:entry.name, bytes:entry.bytes};
  }

  function showDirectoryInfo(text, error = false) {
    directoryInfo.textContent = text;
    directoryInfo.classList.toggle('file-error', error);
  }

  function fileReference(file, time) {
    const modified = Number.isFinite(file.lastModified) ? formatReferenceTime(new Date(file.lastModified)) : '未知';
    return file.name+'\n引用时间：'+formatReferenceTime(time)+'\n文件修改时间：'+modified;
  }
  function directoryReference(entry, note, error = false) {
    showDirectoryInfo(fileReference(entry,new Date(entry.savedAt))+'\n'+note,error);
  }

  async function restoreDirectory() {
    showDirectoryInfo('正在恢复供应商名录缓存…');
    try {
      const entry = await directoryCache.get(directoryKind);
      if (!entry) { showDirectoryInfo('尚未引用'); return; }
      directoryCached = true;
      if (!Number.isFinite(Date.parse(entry.savedAt))) throw Error('引用时间无法读取');
      const source = directorySource(entry);
      try {
        const files = new DataTransfer();
        files.items.add(new File([entry.bytes],entry.name,{lastModified:entry.lastModified,type:entry.type}));
        directoryInput.files = files.files;
      } catch (_) { /* The loaded workbook remains usable if the browser cannot repopulate the input. */ }
      inputs[directoryKind] = {...source, file:directoryInput.files[0],fromCache:true};
      directoryReference(entry, '已从浏览器缓存恢复');
    } catch (_) {
      showDirectoryInfo('供应商名录缓存恢复失败，可重新选择文件。',true);
    } finally { directoryBusy = false; controls(); }
  }

  async function removeDirectory() {
    if (busy || directoryBusy) return;
    directoryBusy = true; controls();
    try {
      if (directoryCached) await directoryCache.remove(directoryKind);
      directoryCached = false;
      directoryInput.value = '';
      delete inputs[directoryKind];
      showDirectoryInfo('尚未引用');
      $('status').textContent = '供应商名录已移除，账期使用采购付款台账，请重新整理。';
    } catch (_) {
      showDirectoryInfo('名录缓存清除失败，原缓存仍保留，请重试。',true);
    } finally { directoryBusy = false; invalidate(); }
  }

  directoryInput.addEventListener('change', async () => {
    if (busy || directoryBusy) return;
    const file = directoryInput.files[0];
    if (!file) { await removeDirectory(); return; }
    directoryBusy = true;
    delete inputs[directoryKind]; invalidate();
    showDirectoryInfo('正在读取 '+file.name+'…');
    try {
      if (file.size > 50*1024*1024) throw Error('单个文件不能超过 50 MB');
      const entry = {name:file.name, type:file.type, lastModified:file.lastModified,
        bytes:await file.arrayBuffer(), savedAt:new Date().toISOString()};
      inputs[directoryKind] = {...directorySource(entry),file};
      try {
        await directoryCache.put(directoryKind,entry);
        directoryCached = true;
        directoryReference(entry, '已自动缓存，下次打开自动恢复');
      } catch (_) {
        directoryReference(entry, directoryCached ? '新名录未能写入缓存，本次可用，下次会恢复上次缓存的名录。' :
          '浏览器未能缓存名录，本次可用，下次打开需要重新选择。',true);
      }
    } catch (e) {
      showDirectoryInfo(file.name+'\n读取失败：'+e.message+(directoryCached?'\n上次缓存仍保留，重新打开可恢复。':''),true);
      $('status').textContent = '请更换或移除无法读取的供应商名录后继续。';
    } finally { directoryBusy = false; controls(); }
  });
  $('removeSupplierDirectory').addEventListener('click',removeDirectory);

  for (const kind of requiredKinds) $(kind+'File').addEventListener('change', async event => {
    const file = event.target.files[0];
    const revision = revisions[kind] = (revisions[kind] || 0)+1;
    delete inputs[kind]; invalidate();
    if (!file) {
      $(kind+'Info').textContent = '尚未引用';$(kind+'Info').classList.remove('file-error');
      if (kind === 'negotiated') $('negotiatedSheet').replaceChildren(new Option('请上传文件',''));
      $('status').textContent = '文件已移除，请上传最新文件后重新整理。'; return;
    }
    const info = $(kind+'Info'); info.classList.remove('file-error'); info.textContent = '正在读取 '+file.name+'…';
    if (kind === 'negotiated') $('negotiatedSheet').replaceChildren(new Option('正在读取…',''));
    try {
      if (file.size > 50*1024*1024) throw Error('单个文件不能超过 50 MB');
      if (kind === 'negotiated' && !/\.xlsx$/i.test(file.name)) throw Error('谈判付款汇总请使用 .xlsx，以保留原表结构和格式');
      const bytes = await file.arrayBuffer();
      if (revision !== revisions[kind]) return;
      const book = readWorkbook(bytes);
      if (kind === 'negotiated') {
        const candidates = FundsCore.negotiatedSheets(book);
        if (!candidates.length) throw Error('没有找到名称包含“谈判付款”的工作表，请重新选择文件');
        $('negotiatedSheet').replaceChildren(new Option(candidates.length===1?'已识别谈判付款工作表':'存在多个谈判付款版本，请选择',''));
        for (const name of candidates) $('negotiatedSheet').add(new Option(name,name));
        if (candidates.length === 1) $('negotiatedSheet').value = candidates[0];
      }
      const source = {book,name:file.name,bytes,file};
      let reference = fileReference(file,new Date());
      if (kind === 'applications') {
        const stats = FundsCore.applicationPaymentStats(source);
        reference += stats ? '\n“是否已付款”列共 '+stats.total+' 条，已填付款日期或已付款标记 '+stats.paid+' 条，空白 '+stats.blank+' 条。' : '\n未找到“是否已付款”列。';
      }
      inputs[kind] = source;
      info.textContent = reference;
      $('status').textContent = '文件已读取。上传四份必需文件并确认谈判工作表后，点击“整理并核对”；供应商名录可选，账期优先使用名录。';
    } catch (e) {
      if (revision !== revisions[kind]) return;
      info.textContent = file.name+'\n读取失败：'+e.message; info.classList.add('file-error');
      $('status').textContent = '请处理文件读取提示后继续。';
      if (kind === 'negotiated') $('negotiatedSheet').replaceChildren(new Option('请重新上传谈判付款汇总',''));
    }
    controls();
  });
  $('negotiatedSheet').addEventListener('change',()=>{invalidate();$('status').textContent='已更换谈判付款工作表，请重新整理并核对。';});
  $('analyze').addEventListener('click',()=>analyze());
  $('onlyPending').addEventListener('change',()=>{if(result)showIssues();});
  $('download').addEventListener('click',async()=>{
    if (!currentSources() || resultRevision !== sourceRevision) { invalidate(); $('status').textContent = '来源文件已更换，请按最新上传版本重新整理后下载。'; return; }
    if (busy || !result || !preparedBlob || pending()) return;
    busy = true; controls(); $('status').textContent = '正在生成付款节奏跟进表，请稍候…';
    let url;
    try {
      if (!await verifySources()) return;
      const blob = preparedBlob;
      const download = nextDownload();
      url = URL.createObjectURL(blob);
      const a = document.createElement('a'); a.href = url; a.download = download.name; document.body.append(a); a.click(); a.remove();
      const saved = rememberDownload(download);
      $('status').textContent = '已生成：'+download.name+(saved?'':'。浏览器未能保存版本号，本次页面内仍会递增。');
    } catch (e) { $('status').textContent = '生成失败：'+e.message; }
    finally { if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);busy=false;controls(); }
  });
  if (window.XLSX && window.JSZip && window.FundsCore && window.FundsExport) {
    controls(); $('status').textContent = '请上传四份必需文件；供应商名录可选。';
    void restoreDirectory();
  } else $('status').textContent = '工具未加载完整，请刷新页面重试。';
})();
