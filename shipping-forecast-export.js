(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'), require('./vendor/jszip.min.js'));
  else root.ShippingForecastExport = factory(root.XLSX, root.JSZip);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X, Zip) {
  'use strict';
  const width = value => [...String(value ?? '')].reduce((n, c) => n + (c.codePointAt(0) > 255 ? 2 : 1), 0);
  const lines = value => String(value ?? '').split(/\r\n?|\n/);
  return async function exportWorkbook(result, selected = result?.rows) {
    if (!result?.headers?.length || !selected?.length) throw Error('没有可下载的发货预估。');
    const numeric = new Set(result.quantityColumns), allowed = new Set(result.rows);
    const rows = selected.map(row => {
      if (!allowed.has(row) || row.values.length !== result.headers.length) throw Error('导出明细与当前结果不一致。');
      return row.values.map((value, c) => {
        if (value == null || value === '') return {t:'s', v:'', z:'@'};
        if (numeric.has(c)) {
          if (typeof value !== 'number' || !Number.isFinite(value)) throw Error('数量异常，无法下载：' + row.source);
          return {t:'n', v:value, z:'0.00'};
        }
        return {t:'s', v:String(value), z:'@'};
      });
    });
    const display = cell => cell.t === 'n' ? X.SSF.format('0.00', cell.v) : cell.v;
    const widths = result.headers.map((h, c) => Math.max(14, Math.min(c === result.headers.length - 1 ? 72 : 48,
      rows.reduce((max, row) => Math.max(max, ...lines(display(row[c])).map(width)), width(h)) + 4)));
    const sheet = X.utils.aoa_to_sheet([result.headers, ...rows]);
    sheet['!cols'] = widths.map(wch => ({wch}));
    sheet['!autofilter'] = {ref:sheet['!ref']};
    const book = X.utils.book_new(); X.utils.book_append_sheet(book, sheet, '发货预估');
    const zip = await Zip.loadAsync(X.write(book, {type:'array', bookType:'xlsx'}));
    let styles = await zip.file('xl/styles.xml').async('string');
    const fonts = '<fonts count="2"><font><sz val="10"/><name val="Helvetica Neue"/><color rgb="FF172033"/></font><font><b/><sz val="10"/><name val="Helvetica Neue"/><color rgb="FFFFFFFF"/></font></fonts>';
    const fills = '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF315B9D"/></patternFill></fill></fills>';
    const border = '<border>' + ['left', 'right', 'top', 'bottom'].map(side => `<${side} style="thin"><color rgb="FFD0D5DD"/></${side}>`).join('') + '<diagonal/></border>';
    const xf = (number, header) => `<xf numFmtId="${number}" fontId="${header ? 1 : 0}" fillId="${header ? 3 : 2}" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>`;
    styles = styles.replace(/<fonts\b[^>]*>[\s\S]*?<\/fonts>/, fonts)
      .replace(/<fills\b[^>]*>[\s\S]*?<\/fills>/, fills)
      .replace(/<borders\b[^>]*>[\s\S]*?<\/borders>/, '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' + border + '</borders>')
      .replace(/<cellXfs\b[^>]*>[\s\S]*?<\/cellXfs>/, '<cellXfs count="4">' + xf(49, false) + xf(49, true) + xf(49, false) + xf(2, false) + '</cellXfs>');
    zip.file('xl/styles.xml', styles);
    let xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    xml = xml.replace(/<c\b([^>]*?)(\/?)>/g, (tag, attrs, end) => {
      const address = attrs.match(/\br="([A-Z]+)(\d+)"/);
      if (!address) return tag;
      const r = Number(address[2]), c = X.utils.decode_col(address[1]);
      return '<c' + attrs.replace(/\s+s="\d+"/, '') + ` s="${r === 1 ? 1 : rows[r - 2][c].t === 'n' ? 3 : 2}"${end}>`;
    });
    xml = xml.replace(/<row\b([^>]*)>/g, (_, attrs) => {
      const r = Number(attrs.match(/\br="(\d+)"/)[1]);
      const lineCount = r === 1 ? 1 : rows[r - 2].reduce((max, cell, c) => Math.max(max,
        lines(display(cell)).reduce((n, line) => n + Math.max(1, Math.ceil(width(line) / (widths[c] - 2))), 0)), 1);
      return '<row' + attrs + ` ht="${r === 1 ? 26 : Math.min(409, lineCount * 14 + 8)}" customHeight="1">`;
    });
    const views = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>';
    xml = xml.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, views);
    zip.file('xl/worksheets/sheet1.xml', xml);
    return zip.generateAsync({type:'uint8array', compression:'DEFLATE'});
  };
});
