(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(
      require('./vendor/xlsx.full.min.js'),
      require('./vendor/jszip.min.js'),
      require('./unregistered-budget-core.js')
    );
  } else {
    root.UnregisteredBudgetExport = factory(root.XLSX, root.JSZip, root.UnregisteredBudgetCore);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (X, Zip, Core) {
  'use strict';

  const COL_WIDTHS = [15, 34, 34, 18, 44, 16, 26, 14, 46, 15, 11, 12];

  function charWidth(str) {
    let w = 0;
    for (const ch of String(str ?? '')) {
      w += ch.codePointAt(0) > 127 ? 2 : 1;
    }
    return w;
  }

  function estimateRowHeight(rowValues) {
    let maxLines = 1;
    for (let c = 0; c < rowValues.length; c++) {
      const val = rowValues[c];
      if (val === null || val === undefined || val === '') continue;
      const lines = String(val)
        .split(/\r?\n/)
        .reduce((acc, line) => acc + Math.max(1, Math.ceil(charWidth(line) / Math.max(COL_WIDTHS[c] - 2, 6))), 0);
      if (lines > maxLines) maxLines = lines;
    }
    return Math.min(409, Math.max(24, maxLines * 16 + 8));
  }

  function buildWorkbookObject(result) {
    const wb = X.utils.book_new();
    for (const sheetName of result.sheetNames) {
      const isTarget = sheetName === result.activeSheetName;
      const ws = {};
      const headers = result.headers;
      // 写入表头
      for (let c = 0; c < headers.length; c++) {
        ws[X.utils.encode_cell({ r: 0, c })] = { t: 's', v: headers[c] };
      }

      let maxRowIdx = 0;
      const rowHeights = [{ hpt: 28 }];

      if (isTarget && result.rows.length > 0) {
        for (let i = 0; i < result.rows.length; i++) {
          const item = result.rows[i];
          const r = i + 1;
          const vals = [
            item.payYm,
            item.supplier,
            item.org,
            item.oaNo || '',
            item.summary,
            item.amount,
            item.term,
            item.paidStatus,
            item.remark,
            item.category,
            item.follower,
            item.applied,
          ];
          for (let c = 0; c < vals.length; c++) {
            const addr = X.utils.encode_cell({ r, c });
            if (c === 5) {
              ws[addr] = { t: 'n', v: item.amount, z: '0' };
            } else {
              ws[addr] = { t: 's', v: vals[c] };
            }
          }
          rowHeights.push({ hpt: estimateRowHeight(vals) });
        }

        const lastDataExcelRow = result.rows.length + 1;
        // 留一个空白分隔行（不写单元格，保持无边框）
        rowHeights.push({ hpt: 16 });
        const totalRowIdx = result.rows.length + 2; // 0-based -> Excel row = lastDataExcelRow + 2
        const totalCells = [
          '合计',
          '',
          '',
          '',
          `共 ${result.rows.length} 笔（筛选时自动小计）`,
          null,
          '',
          '',
          '',
          '',
          '',
          '',
        ];
        for (let c = 0; c < totalCells.length; c++) {
          const addr = X.utils.encode_cell({ r: totalRowIdx, c });
          if (c === 5) {
            ws[addr] = {
              t: 'n',
              f: `SUBTOTAL(9,F2:F${lastDataExcelRow})`,
              v: result.totals.totalIncluded,
              z: '0',
            };
          } else {
            ws[addr] = { t: 's', v: totalCells[c] };
          }
        }
        rowHeights.push({ hpt: 26 });
        maxRowIdx = totalRowIdx;
        ws['!autofilter'] = { ref: `A1:L${lastDataExcelRow}` };
      } else {
        ws['!autofilter'] = { ref: 'A1:L1' };
      }

      ws['!ref'] = X.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxRowIdx, c: 11 } });
      ws['!cols'] = COL_WIDTHS.map(wch => ({ wch }));
      ws['!rows'] = rowHeights;
      X.utils.book_append_sheet(wb, ws, sheetName);
    }
    return wb;
  }

  async function exportWorkbook(result) {
    const book = buildWorkbookObject(result);
    const raw = X.write(book, { type: 'array', bookType: 'xlsx' });
    const zip = await Zip.loadAsync(raw);

    // 定制简洁统一的 OOXML styles.xml：
    // xf 0: 默认无边框（用于未填充区域）
    // xf 1: 表头（#FF34495E 填底，白字加粗，薄灰细边框，居中换行）
    // xf 2: 正文文本（白底，黑字常规，薄灰细边框，居中换行）
    // xf 3: 正文数值（同上，整数格式 0 -> 内置 numFmtId="1"）
    // xf 4: 合计文本（白底，黑字加粗，薄灰细边框，居中换行）
    // xf 5: 合计数值公式（同上，整数格式 0 -> 内置 numFmtId="1"）
    // xf 6: 文本月份（白底，黑字常规，薄灰细边框，居中换行，numFmtId="49" @）
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="10"/><color rgb="FF000000"/><name val="PingFang SC"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="PingFang SC"/></font>
    <font><b/><sz val="10"/><color rgb="FF000000"/><name val="PingFang SC"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF34495E"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9D9D9"/></left>
      <right style="thin"><color rgb="FFD9D9D9"/></right>
      <top style="thin"><color rgb="FFD9D9D9"/></top>
      <bottom style="thin"><color rgb="FFD9D9D9"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="1" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="1" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="49" fontId="0" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
    zip.file('xl/styles.xml', stylesXml);

    const activeIdx = Math.max(0, result.sheetNames.indexOf(result.activeSheetName));
    let wbXml = await zip.file('xl/workbook.xml').async('string');
    const bookViewsTag = `<bookViews><workbookView activeTab="${activeIdx}"/></bookViews>`;
    if (/<bookViews\b/.test(wbXml)) {
      wbXml = wbXml.replace(/<bookViews\b[^>]*>[\s\S]*?<\/bookViews>/, bookViewsTag);
    } else {
      wbXml = wbXml.replace(/<sheets\b/, bookViewsTag + '<sheets');
    }
    zip.file('xl/workbook.xml', wbXml);

    for (let index = 0; index < result.sheetNames.length; index++) {
      const sheetName = result.sheetNames[index];
      const isTarget = sheetName === result.activeSheetName && result.rows.length > 0;
      const totalExcelRow = isTarget ? result.rows.length + 3 : -1;
      const wsPath = `xl/worksheets/sheet${index + 1}.xml`;
      let xml = await zip.file(wsPath).async('string');

      // 设置精确单元格样式索引
      xml = xml.replace(/<c\b([^>]*?)(\/?)>/g, (tag, attrs, selfClose) => {
        const match = attrs.match(/\br="([A-Z]+)(\d+)"/);
        if (!match) return tag;
        const colLetter = match[1];
        const rowNum = Number(match[2]);
        let styleIdx = 2;
        if (rowNum === 1) {
          styleIdx = 1;
        } else if (rowNum === totalExcelRow) {
          styleIdx = colLetter === 'F' ? 5 : 4;
        } else if (colLetter === 'F') {
          styleIdx = 3;
        } else if (colLetter === 'A') {
          styleIdx = 6;
        }
        const cleaned = attrs.replace(/\s+s="\d+"/, '');
        return `<c${cleaned} s="${styleIdx}"${selfClose}>`;
      });

      // 冻结首行及前两列（C2）并设置当前工作表选中状态
      const tabSelected = index === activeIdx ? ' tabSelected="1"' : '';
      const sheetViews =
        `<sheetViews><sheetView${tabSelected} workbookViewId="0">` +
        `<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>` +
        `<selection pane="bottomRight" activeCell="C2" sqref="C2"/>` +
        `</sheetView></sheetViews>`;
      if (/<sheetViews\b/.test(xml)) {
        xml = xml.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, sheetViews);
      } else {
        xml = xml.replace(/<sheetData\b/, sheetViews + '<sheetData');
      }

      // 横向打印适配单页宽度
      const pageSetup = '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>';
      if (/<pageSetup\b/.test(xml)) {
        xml = xml.replace(/<pageSetup\b[^>]*\/>/, pageSetup);
      } else {
        xml = xml.replace(/<\/worksheet>/, pageSetup + '</worksheet>');
      }
      if (!/<sheetPr\b/.test(xml)) {
        xml = xml.replace(/<dimension\b/, '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension');
      }

      zip.file(wsPath, xml);
    }

    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  return {
    buildWorkbookObject,
    exportWorkbook,
  };
});
