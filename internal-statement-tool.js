(()=>{'use strict';
const $=id=>document.getElementById(id),C=InternalStatement,D=InternalStatementDocument,fields=['reconcileDate','cutoff','terms','phone','invoiced','uninvoiced','note'];
const files=new Map(),invalidFiles=new Set(),slots={receipt:'采购入库单',return:'采购退料单'};
let template,source=null,settings=new Map(),models=[],selected=0,page=0,busy=false;
for(let i=0;i<5;i++){const tr=$('invoiceTable').tBodies[0].insertRow();for(const kind of ['month','status','amount']){const td=tr.insertCell(),input=document.createElement(kind==='status'?'select':'input');input.dataset.field=kind;input.setAttribute('aria-label',`货款汇总第 ${i+1} 行${{month:'月份',status:'是否开票',amount:'开具金额'}[kind]}`);if(kind==='status')for(const v of ['','是','否']){const o=document.createElement('option');o.textContent=v;o.value=v;input.append(o);}else if(kind==='month')input.type='month';else input.inputMode='decimal';td.append(input);}}
function current(){return source?.groups[selected];}
function syncPreviewSelectors(){
 const group=current(),byBuyer=source.groups.filter(g=>g.buyer===group.buyer),bySupplier=byBuyer.filter(g=>g.supplier===group.supplier);
 for(const [id,values,value]of [['previewBuyer',source.groups.map(g=>g.buyer),group.buyer],['previewSupplier',byBuyer.map(g=>g.supplier),group.supplier],['previewMonth',bySupplier.map(g=>g.month),group.month]]){
  $(id).replaceChildren();for(const v of new Set(values)){const option=document.createElement('option');option.value=v;option.textContent=id==='previewMonth'?v.slice(0,4)+'年'+Number(v.slice(5))+'月':v;$(id).append(option);}$(id).value=value;
 }
 $('previewContext').textContent=`${group.buyer} / ${group.supplier} / ${group.month.slice(0,4)}年${Number(group.month.slice(5))}月`;
}
function selectStatement(index){
 if(!source?.groups[index]||busy)return;readForm();selected=index;$('statement').value=String(index);syncPreviewSelectors();writeForm();page=0;regenerate();
}
function readForm(){const group=current();if(!group)return;const data=Object.fromEntries(fields.map(k=>[k,$(k).value]));data.invoices=[...$('invoiceTable').tBodies[0].rows].map(row=>Object.fromEntries([...row.querySelectorAll('input,select')].map(el=>[el.dataset.field,el.value])));settings.set(group.key,data);}
function writeForm(){const data=settings.get(current().key);for(const key of fields)$(key).value=data[key];$('balance').value='0.00';$('delivery').value=C.amountText(current().deliveryAmount);$('returns').value=C.amountText(current().returnAmount);[...$('invoiceTable').tBodies[0].rows].forEach((row,i)=>row.querySelectorAll('input,select').forEach(el=>{el.value=data.invoices[i][el.dataset.field];}));}
function clearPreview(message=''){
 const canvas=$('preview');canvas.getContext('2d').clearRect(0,0,canvas.width,canvas.height);canvas.hidden=true;$('previewMessage').textContent=message;$('pageInfo').textContent='';$('previous').disabled=true;$('next').disabled=true;
}
function preview(){const model=models[selected];if(!model){clearPreview($('previewMessage').textContent);return;}page=Math.min(page,model.pages.length-1);D.draw(model,page,$('preview'));$('preview').hidden=false;$('previewMessage').textContent='';$('pageInfo').textContent=`第 ${page+1} / ${model.pages.length} 页`;$('previous').disabled=busy||page===0;$('next').disabled=busy||page===model.pages.length-1;}
function regenerate(){
 if(!source?.groups.length)return false;
 clearPreview();
 try{readForm();models=source.groups.map(g=>{try{return D.layout(g,settings.get(g.key));}catch(e){throw Error(`${g.buyer} / ${g.supplier} / ${g.month}：${e.message}`);}});preview();$('status').textContent=`已读取 ${source.count} 条明细，合并为 ${source.groups.reduce((n,g)=>n+g.items.length,0)} 行；共 ${new Set(source.groups.map(g=>g.buyer)).size} 个采购组织、${source.groups.length} 份对账单。含税金额合计 ￥${C.amountText(source.amount)}。`;$('downloadSection').querySelectorAll('button').forEach(b=>b.disabled=false);return true;}
 catch(e){models=[];clearPreview('预览失败，请核实：'+e.message);$('status').textContent='请核实：'+e.message;$('downloadSection').querySelectorAll('button').forEach(b=>b.disabled=true);return false;}
}
function save(bytes,name,type){const url=URL.createObjectURL(new Blob([bytes],{type})),a=document.createElement('a');a.href=url;a.download=name.replace(/[<>:"/\\|?*\x00-\x1f]/g,'_');a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
async function download(buyer,format){
 if(busy||!regenerate())return;busy=true;document.querySelectorAll('input,select,textarea,button').forEach(el=>el.disabled=true);
 try{
  const selected=models.filter(m=>m.group.buyer===buyer),name=C.fileName(buyer,selected.map(m=>m.group));$('status').textContent='正在生成 '+buyer+' 的 '+format.toUpperCase()+'…';
  const bytes=format==='pdf'?await D.pdf(selected,(done,total)=>{$('status').textContent=`正在生成 PDF：${done} / ${total} 页`;}):await D.xlsx(template,selected);
  if(format==='xlsx'){const saved=XLSX.read(bytes,{type:'array',cellNF:true});if(saved.SheetNames.length!==selected.length)throw Error('导出工作表数量不一致');for(const [i,m]of selected.entries()){const s=saved.Sheets[saved.SheetNames[i]];if(s['B'+m.totalRow]?.v!==Number(C.amountText(m.group.amount))||s['F'+m.subtotalRows.delivery]?.v!==Number(C.amountText(m.group.deliveryAmount))||s['F'+m.subtotalRows.return]?.v!==Number(C.amountText(m.group.returnAmount))||s.A1?.v!==buyer)throw Error('导出金额或采购组织校验失败');}}
  save(bytes,name+'.'+format,format==='pdf'?'application/pdf':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');$('status').textContent='已生成：'+name+'.'+format;
 }catch(e){models=[];clearPreview('生成失败：'+e.message);$('status').textContent='生成失败：'+e.message;}finally{busy=false;document.querySelectorAll('input,select,textarea,button').forEach(el=>el.disabled=false);preview();}
}
async function downloadAllPdf(){
 if(busy||!regenerate())return;busy=true;document.querySelectorAll('input,select,textarea,button').forEach(el=>el.disabled=true);
 try{
  const zip=new JSZip(),names=C.statementFileNames(models.map(m=>m.group));
  for(const [i,model]of models.entries()){
   const bytes=await D.pdf([model],(done,total)=>{$('downloadAllPdf').textContent=`正在生成 PDF：${i+1} / ${models.length}`;$('status').textContent=`正在生成 ${i+1} / ${models.length}：${names[i]}（${done} / ${total} 页）`;});
   const pdf=await PDFLib.PDFDocument.load(bytes);if(pdf.getPageCount()!==model.pages.length)throw Error(names[i]+'：PDF 页数校验失败');
   zip.file(names[i]+'.pdf',bytes);
  }
  $('downloadAllPdf').textContent='正在打包 PDF…';$('status').textContent='正在打包全部 PDF…';const bytes=await zip.generateAsync({type:'uint8array'});
  save(bytes,'内部交易对账单-PDF.zip','application/zip');$('status').textContent=`已生成：内部交易对账单-PDF.zip，共 ${models.length} 份 PDF。`;
 }catch(e){models=[];clearPreview('生成失败：'+e.message);$('status').textContent='生成失败：'+e.message;}finally{busy=false;$('downloadAllPdf').textContent='一键下载全部 PDF（ZIP）';document.querySelectorAll('input,select,textarea,button').forEach(el=>el.disabled=false);preview();}
}
function buyers(){
 $('buyers').replaceChildren();for(const buyer of new Set(source.groups.map(g=>g.buyer))){const groups=source.groups.filter(g=>g.buyer===buyer),card=document.createElement('div');card.className='buyer';const title=document.createElement('strong');title.textContent=buyer;card.append(title);const info=document.createElement('small');info.textContent=groups.length+' 份对账单，含税金额 ￥'+C.amountText(groups.reduce((n,g)=>n+BigInt(g.amount),0n));card.append(info);
 for(const format of ['xlsx','pdf']){const button=document.createElement('button');button.textContent=format==='xlsx'?'下载 Excel':'下载 PDF';button.dataset.format=format;button.dataset.buyer=buyer;button.onclick=()=>download(buyer,format);card.append(button);}$('buyers').append(card);}
}
for(const [kind,label]of Object.entries(slots))$(kind+'File').onchange=async()=>{
 const input=$(kind+'File'),info=$(kind+'Info'),file=input.files[0];if(!file||busy)return;
 readForm();const previousKey=current()?.key;busy=true;for(const k of Object.keys(slots))$(k+'File').disabled=true;
 files.delete(kind);invalidFiles.add(kind);source=null;models=[];selected=0;page=0;clearPreview();$('downloadAllPdf').disabled=true;$('buyers').replaceChildren();
 for(const id of ['formSection','downloadSection','previewSection'])$(id).hidden=true;$('warnings').textContent='';info.textContent='正在读取：'+file.name;
 try{
  if(file.size>30*1024*1024)throw Error('文件超过 30 MB');$('status').textContent='正在读取并整理'+label+'…';await new Promise(r=>setTimeout(r,0));
  const book=XLSX.read(await file.arrayBuffer(),{type:'array',cellNF:true}),entry={kind,book,fileName:file.name},parsed=C.parse([entry]);files.set(kind,entry);invalidFiles.delete(kind);
  info.textContent=file.name+'｜引用时间：'+new Date().toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
  if(kind==='return')info.textContent+='｜退料 '+parsed.count+' 条，数量 '+parsed.quantity+'，金额 ￥'+C.amountText(parsed.amount);
  if(invalidFiles.size){$('status').textContent='请重新上传读取失败的'+[...invalidFiles].map(k=>slots[k]).join('、')+'，完成后生成对账单。';return;}
  source=C.parse([...files.values()]);$('warnings').textContent=[...Object.keys(slots).filter(k=>!files.has(k)).map(k=>slots[k]+'尚未上传，当前对账单仅包含已上传文件。'),...source.warnings].join('\n');
  settings=new Map(source.groups.map(g=>[g.key,settings.get(g.key)||C.defaults(g.month)]));
  if(!source.groups.length){$('status').textContent='已读取文件，但没有明细，请上传含明细的采购入库单或采购退料单。';return;}
  selected=Math.max(0,source.groups.findIndex(g=>g.key===previousKey));$('statement').replaceChildren();source.groups.forEach((g,index)=>{const o=document.createElement('option');o.value=index;o.textContent=`${g.buyer} / ${g.supplier} / ${g.month}`;$('statement').append(o);});$('statement').value=String(selected);
  syncPreviewSelectors();writeForm();buyers();for(const id of ['formSection','downloadSection','previewSection'])$(id).hidden=false;regenerate();
 }catch(e){files.delete(kind);invalidFiles.add(kind);source=null;models=[];$('status').textContent='读取失败：'+e.message;info.textContent=file.name+'（未成功引用）';}
 finally{busy=false;for(const k of Object.keys(slots))$(k+'File').disabled=false;input.value='';preview();}
};
$('statement').onchange=()=>selectStatement(Number($('statement').value));
$('previewBuyer').onchange=()=>selectStatement(source.groups.findIndex(g=>g.buyer===$('previewBuyer').value));
$('previewSupplier').onchange=()=>selectStatement(source.groups.findIndex(g=>g.buyer===current().buyer&&g.supplier===$('previewSupplier').value));
$('previewMonth').onchange=()=>selectStatement(source.groups.findIndex(g=>g.buyer===current().buyer&&g.supplier===current().supplier&&g.month===$('previewMonth').value));
for(const key of fields)$(key).oninput=()=>{readForm();$('downloadSection').querySelectorAll('button').forEach(b=>b.disabled=true);};
$('invoiceTable').oninput=()=>{readForm();$('downloadSection').querySelectorAll('button').forEach(b=>b.disabled=true);};
$('update').onclick=()=>{page=0;regenerate();};$('previous').onclick=()=>{page--;preview();};$('next').onclick=()=>{page++;preview();};
$('downloadAllPdf').onclick=downloadAllPdf;
(async()=>{try{const response=await fetch('assets/internal-statement-template.xlsx?v=20261103-1');if(!response.ok)throw Error('HTTP '+response.status);template=await response.arrayBuffer();$('status').textContent='请分别上传采购入库单和采购退料单；无对应单据时可只上传另一份。';for(const k of Object.keys(slots))$(k+'File').disabled=false;}catch(e){$('status').textContent='内置模板加载失败，请刷新重试：'+e.message;}})();
})();
