(function(root,factory){
  if(typeof module==='object'&&module.exports)module.exports=factory(require('./vendor/xlsx.full.min.js'),require('./vendor/jszip.min.js'),require('./supplier-balances-core.js'));else root.SupplierBalancesExport=factory(root.XLSX,root.JSZip,root.SupplierBalancesCore);
})(typeof globalThis!=='undefined'?globalThis:this,function(X,Zip,Core){
  'use strict';
  const definitions=[{key:'details',name:'供应商明细',formats:{1:'0.00',3:'0'}},{key:'summary',name:'分档汇总',formats:{0:'yyyy-mm-dd',1:'yyyy-mm-dd',3:'0',4:'0.00',5:'0.00%',6:'0'}},{key:'reviews',name:'待匹配复核',formats:{}}];
  const width=v=>[...String(v??'')].reduce((n,c)=>n+(c.codePointAt(0)>255?2:1),0);
  const lineWidth=v=>Math.max(0,...String(v??'').split('\n').map(width));
  async function exportWorkbook(result){
    if(!result||result.errors?.length)throw Error('请先修正读取错误。');
    const book=X.utils.book_new(),prepared=[];
    for(const def of definitions){
      const headers=Core.HEADERS[def.key],rows=result[def.key].map(row=>row.map((v,c)=>{
        if(v==null||v==='')return {t:'s',v:'',z:'@'};
        const format=def.formats[c];
        if(format==='yyyy-mm-dd'){const date=Core.date(v);if(!date)throw Error('统计日期异常');return {t:'n',v:(Date.parse(date+'T00:00:00Z')-Date.UTC(1899,11,30))/86400000,z:format};}
        if(format){if(typeof v!=='number'||!Number.isFinite(v))throw Error('汇总数值异常');return {t:'n',v,z:format};}
        return {t:'s',v:String(v),z:'@'};
      }));
      const sheet=X.utils.aoa_to_sheet([headers,...rows]),widths=headers.map((h,c)=>Math.max(width(h)+5,Math.min(80,rows.reduce((max,r)=>Math.max(max,lineWidth(r[c].t==='n'?X.SSF.format(r[c].z,r[c].v):r[c].v)+3),12))));
      sheet['!cols']=widths.map(wch=>({wch}));sheet['!autofilter']={ref:`A1:${X.utils.encode_col(headers.length-1)}${rows.length+1}`};
      X.utils.book_append_sheet(book,sheet,def.name);prepared.push({rows,widths});
    }
    const zip=await Zip.loadAsync(X.write(book,{type:'array',bookType:'xlsx'}));
    const border=style=>'<border>'+['left','right','top','bottom'].map(s=>`<${s} style="${style}"><color rgb="FF404040"/></${s}>`).join('')+'<diagonal/></border>';
    const xf=(format,header=false,wrap=false)=>`<xf numFmtId="${format}" fontId="${header?1:0}" fillId="${header?3:2}" borderId="${header?1:2}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="${wrap?1:0}"/></xf>`;
    zip.file('xl/styles.xml','<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="等线"/><color rgb="FF172033"/></font><font><b/><sz val="11"/><name val="等线"/><color rgb="FFFFFFFF"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF315B9D"/></patternFill></fill></fills><borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>'+border('thin')+border('hair')+'</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'+xf(49,true)+xf(49)+xf(1)+xf(2)+xf(10)+xf(164)+xf(49,false,true)+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
    for(let i=0;i<prepared.length;i++){
      const path=`xl/worksheets/sheet${i+1}.xml`,{rows,widths}=prepared[i];let xml=await zip.file(path).async('string');
      xml=xml.replace(/<c\b([^>]*?)(\/?)>/g,(tag,attrs,end)=>{const a=attrs.match(/\br="([A-Z]+)(\d+)"/);if(!a)return tag;const r=Number(a[2]),c=X.utils.decode_col(a[1]),cell=rows[r-2]?.[c],wrap=cell&&(/\n/.test(cell.v)||lineWidth(cell.v)>widths[c]-2);const style=r===1?1:({'0':3,'0.00':4,'0.00%':5,'yyyy-mm-dd':6})[cell?.z]||(wrap?7:2);return '<c'+attrs.replace(/\s+s="\d+"/,'')+` s="${style}"${end}>`;});
      xml=xml.replace(/<row\b([^>]*)>/g,(tag,attrs)=>{const r=Number(attrs.match(/\br="(\d+)"/)?.[1]),height=r===1?28:Math.min(409,Math.max(27,...rows[r-2].map((cell,c)=>String(cell.v).split('\n').reduce((n,line)=>n+Math.max(1,Math.ceil(width(line)/(widths[c]-2))),0)*15+10)));return '<row'+attrs+` ht="${height}" customHeight="1">`;});
      const views='<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>';
      xml=/<sheetViews\b/.test(xml)?xml.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/,views):xml.replace('<sheetData>',views+'<sheetData>');zip.file(path,xml);
    }
    return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  }
  return exportWorkbook;
});
