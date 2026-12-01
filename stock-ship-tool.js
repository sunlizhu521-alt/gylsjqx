(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = window.StockShipCore;
  const kinds = ['stock', 'ship'];
  const slots = Object.fromEntries(kinds.map(kind => [kind, {version:0, state:'empty', entries:[], reference:'尚未选择文件夹', ignored:0, page:0}]));
  const pageSize = 100;
  let result = null, canDownload = false, exporting = false;
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const display = value => typeof value === 'number' ? String(value) : String(value ?? '');
  const label = kind => kind === 'stock' ? '备货' : '发货';
  const monthValid = () => /^\d{4}-(?:0[1-9]|1[0-2])$/.test($('reportMonth').value) && Number($('reportMonth').value.slice(0,4)) > 0;
  $('reportMonth').value = new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit'}).format(new Date()).slice(0,7);
  if (!C || !window.StockShipExport || !window.XLSX || !window.JSZip) {
    $('status').textContent = '工具加载失败，请刷新页面后重试。';
    return;
  }

  function controls() {
    for (const kind of kinds) {
      $(kind+'Files').disabled = exporting;
      $('clear-'+kind).hidden = slots[kind].state === 'empty';
      $('clear-'+kind).disabled = exporting;
      $(kind+'FileList').querySelectorAll('input,select').forEach(input => { input.disabled = exporting; });
    }
    $('reportMonth').disabled = exporting;
    $('download').disabled = exporting || !canDownload || !monthValid();
  }
  function preview(kind) {
    const rows = result?.[kind].rows || [], slot = slots[kind];
    const pages = Math.max(1,Math.ceil(rows.length/pageSize));
    slot.page = Math.min(slot.page,pages-1);
    const visible = rows.slice(slot.page*pageSize,(slot.page+1)*pageSize);
    $(kind+'Count').textContent = `（${rows.length} 条）`;
    $(kind+'Preview').innerHTML = '<table><thead><tr>'+C.HEADERS[kind].map(h=>'<th scope="col">'+esc(h)+'</th>').join('')+'</tr></thead><tbody>'+visible.map(row=>'<tr>'+row.map(value=>'<td>'+esc(display(value))+'</td>').join('')+'</tr>').join('')+'</tbody></table>'+(rows.length ? '' : '<p class="muted">暂无明细，下载仍保留表头。</p>');
    $(kind+'Page').textContent = `第 ${slot.page+1} / ${pages} 页`;
    $(kind+'Prev').disabled = slot.page === 0;
    $(kind+'Next').disabled = slot.page+1 >= pages;
  }
  function fileList(kind) {
    const slot = slots[kind], list = $(kind+'FileList');
    list.replaceChildren();
    for (const entry of slot.entries) {
      const li = document.createElement('li');
      const title = document.createElement('strong'); title.textContent = entry.path; li.append(title);
      const status = document.createElement('small');
      status.textContent = entry.error ? '读取失败：'+entry.error : !entry.book ? '正在读取…' : !entry.sheetNames.length ? '请选择读取的工作表' : '读取：'+entry.sheetNames.join('、')+`；${entry.output?.rows.length || 0} 条`;
      if (entry.error || entry.output?.errors.length) status.className = 'error';
      li.append(status);
      if (entry.discovery?.needsChoice) {
        const caption = document.createElement('label'); caption.textContent = '选择工作表';
        const select = document.createElement('select'); select.setAttribute('aria-label',entry.path+' 选择工作表');
        select.append(new Option('请选择，不默认取第一张',''));
        for (const name of entry.discovery.candidates) select.append(new Option(name,name));
        select.value = entry.sheetNames[0] || '';
        select.addEventListener('change',()=>{ entry.sheetNames = select.value ? [select.value] : []; slot.page=0; refresh(); });
        caption.append(select);li.append(caption);
      }
      if (entry.requiresOA) {
        const caption = document.createElement('label'); caption.textContent = '发货OA号（未唯一识别，请补充或确认留空）';
        const input = document.createElement('input');input.type='text';input.value=entry.oaOverride;input.placeholder='MDST-KJFHWC…';input.setAttribute('aria-label',entry.path+' 发货OA号');
        input.addEventListener('change',()=>{ entry.oaOverride=input.value.trim(); if (entry.oaOverride) entry.allowBlankOA=false; refresh(); });
        caption.append(input);li.append(caption);
        const blank = document.createElement('label');blank.className='inline';
        const checkbox=document.createElement('input');checkbox.type='checkbox';checkbox.checked=entry.allowBlankOA;
        checkbox.addEventListener('change',()=>{ entry.allowBlankOA=checkbox.checked; if(checkbox.checked) entry.oaOverride=''; refresh(); });
        blank.append(checkbox,document.createTextNode('确认本文件发货OA号留空'));li.append(blank);
      }
      list.append(li);
    }
  }
  function refresh() {
    result = {stock:{rows:[]},ship:{rows:[]}};
    const errors=[], warnings=[], pending=[];
    let reading=false, readyFiles=0;
    for (const kind of kinds) {
      const slot=slots[kind];
      reading ||= slot.state==='reading';
      $(kind+'Reference').textContent=slot.reference;
      if(slot.state==='error') errors.push(label(kind)+'文件夹：没有可读取的 Excel 文件，请重新选择。');
      if(slot.ignored) warnings.push(label(kind)+`文件夹：已忽略 ${slot.ignored} 个非Excel、隐藏或临时文件。`);
      for(const entry of slot.entries) {
        entry.output=null;
        if(entry.error){errors.push(entry.path+'：'+entry.error);continue;}
        if(!entry.book)continue;
        if(!entry.sheetNames.length){pending.push(entry.path+'：请选择工作表。');continue;}
        try {
          entry.output=C.read(entry.book,kind,entry);
          entry.requiresOA ||= entry.output.needsOA;
          if(entry.output.needsOA && !entry.output.errors.length) pending.push(entry.path+'：未找到唯一发货OA号，请补充或确认留空。');
          errors.push(...entry.output.errors);warnings.push(...entry.output.warnings);
          result[kind].rows.push(...entry.output.rows);readyFiles++;
        }catch(error){errors.push(entry.path+'：'+error.message);}
      }
      fileList(kind);
      preview(kind);
    }
    const issues=[...errors,...pending,...warnings];
    $('issues').replaceChildren();
    for(let i=0;i<issues.length;i++){
      const li=document.createElement('li');li.textContent=issues[i];if(i<errors.length+pending.length)li.className='error';$('issues').append(li);
    }
    $('issueCount').textContent=String(issues.length);$('issuePanel').hidden=!issues.length;
    if(errors.length || pending.length) $('issuePanel').open=true;
    canDownload=!reading && readyFiles>0 && !errors.length && !pending.length;
    $('result').hidden=!readyFiles || reading;
    if(reading) $('status').textContent='正在读取文件夹，请稍候…';
    else if(errors.length || pending.length) $('status').textContent=`还有 ${errors.length+pending.length} 项需要处理，当前结果不完整，暂不能下载。请查看文件清单和核对提示。`;
    else if(!readyFiles) $('status').textContent='请选择备货文件夹或发货文件夹。';
    else if(!monthValid()) $('status').textContent='请选择有效的文件命名月份。';
    else $('status').textContent=`整理完成：备货 ${result.stock.rows.length} 条，发货 ${result.ship.rows.length} 条。${warnings.length?'请留意下方提示；可以下载。':'可以下载。'}`;
    controls();
  }
  for(const kind of kinds){
    const slot=slots[kind];
    $(kind+'Files').addEventListener('change',async()=>{
      const selected=Array.from($(kind+'Files').files || []);
      if(!selected.length || exporting)return;
      const version=++slot.version;
      const files=selected.filter(file=>C.eligiblePath(file.webkitRelativePath || file.name)).sort((a,b)=>(a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name,'zh-CN',{numeric:true}));
      Object.assign(slot,{state:files.length?'reading':'error',entries:files.map(file=>({file,path:file.webkitRelativePath || file.name,book:null,sheetNames:[],oaOverride:'',allowBlankOA:false,error:'',requiresOA:false})),ignored:selected.length-files.length,page:0});
      const folder=(selected[0].webkitRelativePath || '').split('/').slice(0,-1)[0] || label(kind)+'文件夹';
      slot.reference=`${folder} · ${files.length} 个 Excel 文件\n引用时间：${new Date().toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false})}`;
      refresh();
      for(const entry of slot.entries){
        if(version!==slot.version)return;
        try{
          if(entry.file.size>60*1024*1024)throw Error('文件超过60 MB，请缩小后重新选择');
          const bytes=await entry.file.arrayBuffer();if(version!==slot.version)return;
          let book;
          try{book=await C.readBook(bytes);}
          catch(_){throw Error('文件无法读取，可能已损坏、加密或格式不符。请用 WPS/Excel 重新另存为 .xlsx 后上传。');}
          if(version!==slot.version)return;
          const discovery=C.discover(book,kind);
          Object.assign(entry,{book,discovery,sheetNames:discovery.selectedNames});
        }catch(error){if(version!==slot.version)return;entry.error=error.message;}
      }
      if(version!==slot.version)return;
      slot.state=files.length?'ready':'error';$(kind+'Files').value='';refresh();
    });
    $('clear-'+kind).addEventListener('click',()=>{
      if(exporting)return;
      slot.version++;Object.assign(slot,{state:'empty',entries:[],reference:'尚未选择文件夹',ignored:0,page:0});$(kind+'Files').value='';refresh();
    });
    $(kind+'Prev').addEventListener('click',()=>{slot.page=Math.max(0,slot.page-1);preview(kind);});
    $(kind+'Next').addEventListener('click',()=>{slot.page++;preview(kind);});
  }
  $('reportMonth').addEventListener('change',refresh);
  $('download').addEventListener('click',async()=>{
    if(exporting || !canDownload || !monthValid())return;
    exporting=true;controls();$('status').textContent='正在生成 Excel…';
    let url;
    try{
      const name=C.filename($('reportMonth').value),bytes=await window.StockShipExport(result);
      url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
      $('status').textContent='已生成：'+name;
    }catch(error){$('status').textContent='导出失败：'+error.message+'。可重试下载。';}
    finally{if(url)setTimeout(()=>URL.revokeObjectURL(url),1000);exporting=false;controls();}
  });
  refresh();
})();
