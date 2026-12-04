(function(){
  'use strict';
  const $=id=>document.getElementById(id),Core=SupplierBalancesCore,roles=['finance','purchases'],sources={},workers={},tokens={},pages={details:0,summary:0,reviews:0},pageSize=50;
  const names={details:'供应商明细',summary:'分档汇总',reviews:'待匹配复核'},versionKey='supplier-balances-download-version';
  let result=null,folder=null,revision=0,saving=false;
  try{document.documentElement.dataset.theme=localStorage.getItem('dpc-theme')==='dark'?'dark':'';const n=Number(localStorage.getItem(versionKey)||0);$('version').value=Number.isSafeInteger(n)&&n>=0?n+1:1;}catch(_){}
  function invalidate(){revision++;result=null;$('results').hidden=true;$('results').replaceChildren();$('download').disabled=true;}
  function status(message,error=false){$('status').textContent=message;$('status').classList.toggle('error',error);}
  function available(){return roles.every(role=>sources[role])&&!roles.some(role=>workers[role]);}
  function controls(){const ready=available();$('generate').disabled=!ready||saving;$('download').disabled=!result||!ready||saving;$('chooseFolder').disabled=saving;}
  function calculate(){
    invalidate();if(!available()){controls();return;}
    try{
      const finance=sources.finance;
      const period=!finance.period&&$('coverageConfirmed').checked?{start:Core.date($('start').value),end:Core.date($('end').value)}:finance.period;
      result=Core.calculate({finance:{...finance,period},purchases:sources.purchases,start:$('start').value,end:$('end').value});
      Object.keys(pages).forEach(k=>pages[k]=0);render();const s=result.stats;
      status(`已整理 ${s.suppliers} 家供应商；财务主表匹配 ${s.matched} 家；入库数量 ${s.quantity}；已知采购应付金额 ${s.amount.toFixed(6)} 万元。复核及确认记录 ${result.reviews.length} 项，可随分析表下载。`);
    }catch(error){result=null;status(error.message,true);}controls();
  }
  function reference(role,file,message){$(role+'Reference').textContent=`${file.name}\n引用时间：${new Intl.DateTimeFormat('zh-CN',{timeZone:'Asia/Shanghai',dateStyle:'short',timeStyle:'medium'}).format(new Date())}\n${message}`;}
  for(const role of roles){
    tokens[role]=0;
    $(role+'File').addEventListener('change',()=>{
      const file=$(role+'File').files[0];workers[role]?.terminate();delete workers[role];delete sources[role];const token=++tokens[role];invalidate();$('clear-'+role).hidden=!file;
      if(role==='finance'){$('start').value='';$('end').value='';$('coverageConfirmed').checked=false;$('manualCoverage').hidden=true;}
      if(!file){$(role+'Reference').textContent='尚未上传';status('请上传两份文件。');controls();return;}
      if(!/\.xlsx$/i.test(file.name)||file.size>250*1024*1024){reference(role,file,'读取失败');status('请上传不超过250MB的xlsx文件。',true);controls();return;}
      reference(role,file,'正在读取…');status('正在后台读取文件，大表请稍候。');
      const worker=new Worker('supplier-balances-worker.js');workers[role]=worker;controls();
      const failed=message=>{if(token!==tokens[role])return;worker.terminate();delete workers[role];delete sources[role];invalidate();reference(role,file,'读取失败：'+message);status('读取失败：'+message,true);controls();};
      worker.onerror=()=>failed('后台读取失败，请重新选择文件或刷新后重试。');
      worker.onmessage=({data})=>{
        if(token!==tokens[role])return;if(data.progress){reference(role,file,data.progress);return;}if(data.error){failed(data.error);return;}
        worker.terminate();delete workers[role];sources[role]=data.source;
        const sheets=role==='finance'?[data.source.sheet,...(data.source.internal?['内部交易应付单']:[])]:[data.source.orders.sheet,data.source.receipts.sheet];
        reference(role,file,'已识别：'+sheets.join('、'));
        if(role==='finance'){
          const p=data.source.period;$('start').value=p?.start||'';$('end').value=p?.end||'';$('manualCoverage').hidden=!!p;
          $('periodNote').textContent=p?`往来款表覆盖：${p.start} 至 ${p.end}（含首尾日期）。`:'未识别到时间范围，请填写期间；核对完整覆盖后勾选确认。未确认覆盖时金额保留待分档。';
        }
        controls();if(available()&&$('start').value&&$('end').value)calculate();else status(available()?'请填写统计期间后整理。':'请继续上传另一份文件。');
      };
      worker.postMessage({role,file});
    });
    $('clear-'+role).onclick=()=>{$(role+'File').value='';$(role+'File').dispatchEvent(new Event('change'));};
  }
  ['start','end','coverageConfirmed'].forEach(id=>$(id).addEventListener('change',()=>{invalidate();controls();status('期间已变更，请重新整理。');}));
  $('generate').onclick=calculate;
  const display=(key,value,c)=>value==null?'':(key==='details'&&c===1||key==='summary'&&c===4)?XLSX.SSF.format('0.00',value):key==='summary'&&c===5?XLSX.SSF.format('0.00%',value):(key==='details'&&c===3||key==='summary'&&[3,6].includes(c))?XLSX.SSF.format('0',value):String(value);
  function render(){
    $('results').hidden=false;$('results').replaceChildren();
    for(const key of Object.keys(names)){
      const rows=result[key],page=pages[key],section=document.createElement('section'),h=document.createElement('h2');h.textContent=`${names[key]}（${rows.length}条）`;section.append(h);
      const box=document.createElement('div');box.className='preview';const table=document.createElement('table'),head=document.createElement('thead'),tr=document.createElement('tr');
      Core.HEADERS[key].forEach(label=>{const th=document.createElement('th');th.textContent=label;tr.append(th);});head.append(tr);table.append(head);const body=document.createElement('tbody');
      rows.slice(page*pageSize,(page+1)*pageSize).forEach(row=>{const tr=document.createElement('tr');row.forEach((v,c)=>{const td=document.createElement('td');td.textContent=display(key,v,c);tr.append(td);});body.append(tr);});table.append(body);box.append(table);section.append(box);
      const pager=document.createElement('div');pager.className='pager';const prev=document.createElement('button'),next=document.createElement('button'),label=document.createElement('span');prev.textContent='上一页';next.textContent='下一页';label.textContent=`${page+1} / ${Math.max(1,Math.ceil(rows.length/pageSize))}`;prev.disabled=page===0;next.disabled=(page+1)*pageSize>=rows.length;prev.onclick=()=>{pages[key]--;render();};next.onclick=()=>{pages[key]++;render();};pager.append(prev,label,next);section.append(pager);$('results').append(section);
    }
  }
  async function directoryVersion(directory=folder){let max=0;for await(const [name,handle] of directory.entries()){const m=/^供应商往来款及金额分级_V(\d+)\.xlsx$/i.exec(name);if(handle.kind==='file'&&m)max=Math.max(max,Number(m[1]));}return max+1;}
  if(typeof window.showDirectoryPicker==='function'){
    $('chooseFolder').hidden=false;$('chooseFolder').onclick=async()=>{try{const selected=await window.showDirectoryPicker({mode:'readwrite'}),version=await directoryVersion(selected);folder=selected;$('version').value=version;$('version').disabled=true;$('saveNote').textContent=`保存至：${folder.name}。下载时按此文件夹已有V版本自动续版，保留原文件。`;}catch(error){if(error.name!=='AbortError')status('无法选择保存文件夹：'+error.message,true);}};
  }
  $('download').onclick=async()=>{
    if(!result||!available())return;const current=result,stamp=revision;
    saving=true;controls();
    try{
      let version=folder?await directoryVersion():Number($('version').value);
      if(!Number.isSafeInteger(version)||version<1)throw Error('版本号必须为正整数。');
      const bytes=await SupplierBalancesExport(current);if(revision!==stamp)throw Error('文件或期间已变更，请重新整理后下载。');
      if(folder)version=await directoryVersion();
      if(revision!==stamp)throw Error('文件或期间已变更，请重新整理后下载。');
      const filename=`供应商往来款及金额分级_V${version}.xlsx`;
      if(folder){const handle=await folder.getFileHandle(filename,{create:true}),writer=await handle.createWritable();try{await writer.write(bytes);await writer.close();}catch(error){await writer.abort().catch(()=>{});throw error;}}
      else {const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})),a=document.createElement('a');a.href=url;a.download=filename;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
      try{localStorage.setItem(versionKey,String(Math.max(version,Number(localStorage.getItem(versionKey)||0))));}catch(_){}
      $('version').value=version+1;status((folder?'已保存：':'已生成下载：')+filename);
    }catch(error){status('下载失败：'+error.message,true);}finally{saving=false;controls();}
  };
})();
