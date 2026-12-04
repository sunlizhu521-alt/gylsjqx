(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'), require('./vendor/jszip.min.js'), require('./kingdee-purchase-core.js'));
  else root.KingdeePurchaseExport = factory(root.XLSX, root.JSZip, root.KingdeePurchaseCore);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X, Zip, Core) {
  'use strict';
  const definitions = [
    {key:'orders', name:'采购订单汇总', numbers:[10,11,12], dates:[6]},
    {key:'receipts', name:'采购入库汇总', numbers:[13,14], dates:[7]},
    {key:'deliveries', name:'交付情况', numbers:[16,17], dates:[13,14,15], multiDates:[13,15]}
  ];
  const width = value => [...String(value)].reduce((n, ch) => n + (ch.codePointAt(0) > 255 ? 2 : 1), 0);
  const lines = value => String(value).split(/\r\n?|\n/);
  const displayWidth = value => lines(value).reduce((max, line) => Math.max(max, width(line)), 0);
  const displayed = cell => cell.t === 'n' ? X.SSF.format(cell.z, cell.v) : cell.v;

  function dateSerial(value, location) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value));
    if (!match) throw Error(location + ' 日期异常，不能导出');
    const [year, month, day] = match.slice(1).map(Number), date = new Date(0);
    date.setUTCFullYear(year, month - 1, day);date.setUTCHours(0,0,0,0);
    if (year < 1900 || date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) throw Error(location + ' 日期异常，不能导出');
    const serial = (date.getTime() - Date.UTC(1899,11,30)) / 86400000;
    return serial < 61 ? serial - 1 : serial;
  }

  function cellsFor(row, definition, index) {
    const {key,name,numbers,dates} = definition, count = Core.HEADERS[key].length;
    if (!Array.isArray(row) || row.length !== count) throw Error(`${name}第 ${index + 2} 行必须为 ${count} 列`);
    return row.map((value, column) => {
      if (value == null || value === '') return {t:'s', v:'', z:'@'};
      const location = `${name}!${X.utils.encode_col(column)}${index + 2}`;
      if (dates.includes(column)) {
        const values = lines(value);
        if (definition.multiDates?.includes(column) && values.length>1) {
          values.forEach(date=>dateSerial(date,location));
          return {t:'s', v:values.join('\n'), z:'@'};
        }
        return {t:'n', v:dateSerial(value,location), z:'yyyy-mm-dd'};
      }
      if (numbers.includes(column)) {
        if (typeof value !== 'number' || !Number.isFinite(value)) throw Error(location + ' 数量异常，不能导出');
        return {t:'n', v:value, z:'0'};
      }
      if (!['string','number','boolean'].includes(typeof value)) throw Error(location + ' 文本字段异常，不能导出');
      return {t:'s', v:String(value), z:'@'};
    });
  }

  return async function exportWorkbook(result) {
    if (!result || result.errors?.length) throw Error('存在读取错误，不能导出');
    const book = X.utils.book_new(), prepared = [];
    for (const definition of definitions) {
      const {key,name} = definition, source = result[key]?.rows ?? [];
      if (!Array.isArray(source)) throw Error(name + '记录格式异常');
      const headers = Core.HEADERS[key], rows = source.map((row,index) => cellsFor(row,definition,index));
      const sheet = X.utils.aoa_to_sheet([headers, ...rows]);
      const widths = headers.map((header,c) => Math.min(250,Math.max(12,width(header)+4,rows.reduce((max,row) => Math.max(max,displayWidth(displayed(row[c]))),0)+3)));
      sheet['!cols'] = widths.map(wch => ({wch}));
      sheet['!autofilter'] = {ref:`A1:${X.utils.encode_col(headers.length-1)}${rows.length+1}`};
      X.utils.book_append_sheet(book,sheet,name);prepared.push({rows,widths});
    }
    const zip = await Zip.loadAsync(X.write(book,{type:'array',bookType:'xlsx'}));
    let styles = await zip.file('xl/styles.xml').async('string');
    const fonts = '<fonts count="2"><font><sz val="11"/><color rgb="FF172033"/><name val="等线"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="等线"/></font></fonts>';
    const fills = '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF315B9D"/><bgColor indexed="64"/></patternFill></fill></fills>';
    const borders = '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>' + ['thin','hair'].map(style => '<border>' + ['left','right','top','bottom'].map(side => `<${side} style="${style}"><color rgb="FF404040"/></${side}>`).join('') + '<diagonal/></border>').join('') + '</borders>';
    const xf = (format,header=false,wrap=false) => `<xf numFmtId="${format}" fontId="${header?1:0}" fillId="${header?3:2}" borderId="${header?1:2}" xfId="0" applyNumberFormat="1" applyAlignment="1" applyBorder="1" applyFill="1" applyFont="1"><alignment horizontal="center" vertical="center" wrapText="${wrap?1:0}"/></xf>`;
    const xfs = '<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' + xf(49,true) + xf(49) + xf(1) + xf(49,false,true) + xf(164) + '</cellXfs>';
    const formats = '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>';
    styles = /<numFmts\b/.test(styles) ? styles.replace(/<numFmts\b[^>]*(?:\/>|>[\s\S]*?<\/numFmts>)/,formats) : styles.replace(/<fonts\b/,formats + '<fonts');
    styles = styles.replace(/<fonts\b[^>]*>[\s\S]*?<\/fonts>/,fonts).replace(/<fills\b[^>]*>[\s\S]*?<\/fills>/,fills).replace(/<borders\b[^>]*>[\s\S]*?<\/borders>/,borders).replace(/<cellXfs\b[^>]*>[\s\S]*?<\/cellXfs>/,xfs);
    zip.file('xl/styles.xml',styles);
    for (let i=0;i<prepared.length;i++) {
      const path = `xl/worksheets/sheet${i+1}.xml`, {rows,widths} = prepared[i];
      let xml = await zip.file(path).async('string');
      xml = xml.replace(/<c\b([^>]*?)(\/?)>/g,(tag,attrs,end) => {
        const match = attrs.match(/\br="([A-Z]+)(\d+)"/);if (!match) return tag;
        const r=Number(match[2]),c=X.utils.decode_col(match[1]),cell=rows[r-2]?.[c];
        const wrap=cell && (lines(cell.v).length>1 || displayWidth(cell.v)>widths[c]-2);
        const style=r===1?1:cell?.z==='yyyy-mm-dd'?5:cell?.t==='n'?3:wrap?4:2;
        return '<c' + attrs.replace(/\s+s="\d+"/,'') + ` s="${style}"${end}>`;
      });
      xml = xml.replace(/<row\b([^>]*)>/g,(tag,attrs) => {
        const r=Number(attrs.match(/\br="(\d+)"/)?.[1]);
        const count=r===1?1:rows[r-2].reduce((max,cell,c) => Math.max(max,lines(displayed(cell)).reduce((n,line) => n+Math.max(1,Math.ceil(width(line)/Math.max(1,widths[c]-2))),0)),1);
        return '<row' + attrs.replace(/\s+(?:ht|customHeight)="[^"]*"/g,'') + ` ht="${r===1?28:Math.min(409,Math.max(26,count*15+8))}" customHeight="1">`;
      });
      const views = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>';
      xml=/<sheetViews\b/.test(xml)?xml.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/,views):xml.replace(/<sheetData\b/,views+'<sheetData');
      zip.file(path,xml);
    }
    return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  };
});
