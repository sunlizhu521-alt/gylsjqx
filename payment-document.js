/* Template-based DOCX editing and shared, measured A4 layouts. */
(function () {
  'use strict';
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const C = PaymentCore;
  const FONT = '"SimSun", "Songti SC", "STSong", serif';
  const PAGE = { width: 841.9, height: 595.3 };
  const PRINT_MARGIN = 22.68; // 8 mm: keep table strokes inside the printable area.
  const BORDER_WIDTH = .75;
  const EXTENDED_TEMPLATE_FIELDS = [...C.fields.slice(0, 6), '应付日期', '账期', ...C.fields.slice(6)];
  const NEW_TEMPLATE_FIELDS = ['供应商全称', '开户银行及账号', '合同编号', '本次申请付款金额', '应付日期', '账期', '合同金额', '票据状态', '付款事由', '对接人'];
  const SINGLE_LINE_FIELDS = new Set(['供应商全称', '合同编号', '本次申请付款金额', '应付日期', '对接人']);
  const children = (e, name) => [...e.children].filter(c => c.namespaceURI === W && c.localName === name);
  const all = (e, name) => [...e.getElementsByTagNameNS(W, name)];
  const attr = (e, name) => e?.getAttributeNS(W, name);
  function node(doc, name, attrs = {}) {
    const e = doc.createElementNS(W, 'w:' + name);
    for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, 'w:' + k, String(v));
    return e;
  }
  function prop(parent, name, attrs = {}) {
    let e = children(parent, name)[0];
    if (!e) { e = node(parent.ownerDocument, name); parent.prepend(e); }
    for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, 'w:' + k, String(v));
    return e;
  }
  function remove(parent, names) { for (const name of names) children(parent, name).forEach(e => e.remove()); }
  function paragraphText(p) {
    let out = '';
    for (const e of p.getElementsByTagName('*')) {
      if (e.namespaceURI !== W) continue;
      if (e.localName === 't') out += e.textContent;
      if (e.localName === 'br' || e.localName === 'cr') out += '\n';
      if (e.localName === 'tab') out += '    ';
    }
    return out;
  }
  const cellText = cell => children(cell, 'p').map(paragraphText).join('\n');
  function putText(target, value) {
    const doc = target.ownerDocument;
    let p = target.localName === 'p' ? target : children(target, 'p')[0];
    if (!p) { p = node(doc, 'p'); target.append(p); }
    if (target !== p) children(target, 'p').slice(1).forEach(e => e.remove());
    const rp = all(p, 'rPr')[0]?.cloneNode(true);
    [...p.children].filter(e => e.localName !== 'pPr').forEach(e => e.remove());
    const r = node(doc, 'r'); if (rp) r.append(rp);
    String(value).split('\n').forEach((s, i) => {
      if (i) r.append(node(doc, 'br'));
      const t = node(doc, 't'); t.setAttribute('xml:space', 'preserve'); t.textContent = s; r.append(t);
    });
    p.append(r);
  }
  function parseXml(s) {
    const doc = new DOMParser().parseFromString(s, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('模板 XML 无法读取');
    return doc;
  }
  async function readTemplate(bytes) {
    if (bytes.byteLength > 10 * 1024 * 1024) throw new Error('模板请控制在 10 MB 以内');
    const zip = await JSZip.loadAsync(bytes).catch(() => {
      throw new Error('无法读取 Word 模板，请检查文件是否损坏、加密或不是 .docx 格式');
    });
    const file = zip.file('word/document.xml');
    if (!file) throw new Error('请选择有效的 .docx 模板');
    const xml = await file.async('string');
    if (xml.length > 2000000) throw new Error('模板结构过大');
    const doc = parseXml(xml), body = all(doc, 'body')[0];
    if (!body) throw new Error('模板缺少正文');
    const tables = children(body, 'tbl');
    const paragraphs = children(body, 'p').filter(p => paragraphText(p).trim());
    const tableRows = tables.map(t => children(t, 'tr'));
    const counts = tableRows.map(rs => rs.length);
    const headings = tableRows[1]?.[0] ? children(tableRows[1][0], 'tc').map(cell => cellText(cell).replace(/\s/g, '')).map(heading => heading === '备注' ? '对接人' : heading) : [];
    const fields = headings.join('|') === ['序号', ...C.fields].join('|') ? C.fields.slice()
      : headings.join('|') === ['序号', ...EXTENDED_TEMPLATE_FIELDS].join('|') ? EXTENDED_TEMPLATE_FIELDS.slice()
      : headings.join('|') === ['序号', ...NEW_TEMPLATE_FIELDS].join('|') ? NEW_TEMPLATE_FIELDS.map(field => field === '合同金额' ? '合同总金额' : field) : null;
    const columns = (fields?.length || 0) + 1;
    const labels = ['申请部门', '经办人', '付款类型', '汇总付款总金额', '计划付款日期'];
    if (tables.length === 4 && ![3, 4].includes(counts[2])) {
      throw new Error(`审批意见表有 ${counts[2]} 行，支持 3 行或 4 行审批，每行 2 列`);
    }
    if (!fields || tables.length !== 4 || paragraphs.length !== 5 || counts[0] !== 3 || counts[1] < 3 || counts[3] !== 2 ||
        !paragraphText(paragraphs[0]).includes('付款申请单') || !paragraphText(paragraphs[1]).includes('申请日期') ||
        !paragraphText(paragraphs[2]).includes('付款明细') || !paragraphText(paragraphs[3]).includes('审批意见') || !paragraphText(paragraphs[4]).includes('财务办结记录') ||
        !labels.every(s => tables[0].textContent.includes(s)) ||
        children(tableRows[0][0], 'tc').length !== 4 || children(tableRows[0][1], 'tc').length !== 2 || children(tableRows[0][2], 'tc').length !== 4 ||
        !tableRows[1].slice(1, -1).every(r => children(r, 'tc').length === columns) ||
        children(tableRows[1].at(-1), 'tc').length !== columns - 2 || !cellText(children(tableRows[1].at(-1), 'tc')[0]).includes('合计') ||
        ![...tableRows[2], ...tableRows[3]].every(r => children(r, 'tc').length === 2)) {
      throw new Error('模板结构不兼容：请使用与付款申请模板相同的四张表、明细列及章节结构');
    }
    const metadata = tableRows[0].map(r => children(r, 'tc'));
    if ([cellText(metadata[0][0]), cellText(metadata[0][2]), cellText(metadata[1][0]), cellText(metadata[2][0]), cellText(metadata[2][2])].map(s => s.trim()).join('|') !== labels.join('|') ||
        [...body.children].some(e => !['p', 'tbl', 'sectPr'].includes(e.localName))) {
      throw new Error('模板字段位置不兼容，请保留付款申请模板的标签及排列顺序');
    }
    const unsupported = ['drawing', 'pict', 'altChunk', 'sdt', 'fldChar', 'fldSimple', 'ins', 'del', 'vMerge', 'hyperlink', 'footnoteReference', 'endnoteReference'];
    if (unsupported.some(n => all(body, n).length) || all(doc, 'sectPr').length !== 1 || children(body, 'sectPr').length !== 1 ||
        all(doc, 'headerReference').length || all(doc, 'footerReference').length || all(body, 'tbl').length !== 4) {
      throw new Error('模板含不支持的图片、嵌套表格、修订、域或页眉页脚，请使用同结构的普通表格模板');
    }
    for (const t of tables) {
      const grid = children(children(t, 'tblGrid')[0] || t, 'gridCol');
      if (!grid.length || grid.some(e => !(Number(attr(e, 'w')) > 0))) throw new Error('模板表格列宽无效');
      if (t === tables[1] && grid.length !== columns) throw new Error('模板明细列宽与表头数量不一致');
      for (const r of children(t, 'tr')) {
        if (children(r, 'tc').reduce((n, c) => n + Number(attr(children(c, 'tcPr')[0]?.getElementsByTagNameNS(W, 'gridSpan')[0], 'val') || 1), 0) !== grid.length) throw new Error('模板合并单元格结构不兼容');
      }
    }
    return { bytes, xml, fields };
  }
  function fill(template, group, rowOffset = 0) {
    const fields = template.fields || C.fields;
    const doc = parseXml(template.xml), body = all(doc, 'body')[0];
    for (const p of children(body, 'p')) if (!paragraphText(p).trim()) p.remove();
    const ps = children(body, 'p'), ts = children(body, 'tbl');
    putText(ps[0], group.subject + '付款申请单');
    putText(ps[1], '申请日期：' + displayDate(group.info['申请日期']));
    const rs = children(ts[0], 'tr');
    putText(children(rs[0], 'tc')[1], group.info['申请部门']);
    putText(children(rs[0], 'tc')[3], group.info['经办人']);
    const typeCell = children(rs[1], 'tc')[1];
    putText(typeCell, '☑ 采购货款    □ 服务费用    □ 模具款    □ 尾款    □ 预付款    □ 其他＿＿＿＿＿＿＿＿');
    putText(children(rs[2], 'tc')[1], `小写：￥${C.money(group.total)}\n大写：${C.upper(group.total)}`);
    const payment = children(rs[2], 'tc')[3];
    putText(payment, `${displayDate(group.info['计划付款日期'])}\n付款方式：☑ 对公转账  □ 其他＿＿`);
    const rows = children(ts[1], 'tr'), proto = rows[1].cloneNode(true), total = rows.at(-1);
    // Compact these two headings before reducing detail type or adding a page.
    const headings = children(rows[0], 'tc');
    const contactColumn = fields.indexOf('对接人') + 1;
    if (contactColumn && cellText(headings[contactColumn]).replace(/\s/g, '') === '备注') putText(headings[contactColumn], '对接人');
    for (const [field, heading] of [['合同总金额', '合同\n总金额'], ['已付金额', '已付\n金额']]) {
      const col = fields.indexOf(field) + 1;
      if (col && cellText(headings[col]).replace(/\s/g, '') === field) putText(headings[col], heading);
    }
    rows.slice(1, -1).forEach(r => r.remove());
    group.rows.forEach((r, i) => {
      const tr = proto.cloneNode(true);
      const values = [String(rowOffset + i + 1), ...fields.map(f => f === '本次申请付款金额' ? C.money(r._cents) : f === '开户银行及账号' ? C.bankSummary(r._resolvedBank ?? r[f], r['供应商全称']).value : C.text(r[f]))];
      children(tr, 'tc').forEach((cell, j) => putText(cell, SINGLE_LINE_FIELDS.has(fields[j - 1]) ? values[j].replace(/\r\n|[\r\n]/g, ' ') : values[j]));
      ts[1].insertBefore(tr, total);
    });
    putText(children(total, 'tc')[1], `本次申请付款合计（小写）￥${C.money(group.total)}`);
    return { doc, body, fields };
  }
  function displayDate(value) {
    return value ? value.replace(/^(\d+)-(\d+)-(\d+)$/, '$1年$2月$3日') : '＿＿＿＿年＿＿月＿＿日';
  }
  function wrap(value, width, measure) {
    const lines = [];
    for (const part of value.split('\n')) {
      let line = '';
      for (const ch of part) {
        if (line && measure(line + ch) > width) { lines.push(line); line = ''; }
        if (measure(ch) > width) throw new Error('列宽不足，无法完整排入文字');
        line += ch;
      }
      lines.push(line);
    }
    return lines;
  }
  function paragraphModel(p, size, line, width, context, title = false, noWrap = false) {
    size = Math.max(1, Math.floor(size * 2) / 2);
    line = Math.ceil(line * 20) / 20;
    const value = paragraphText(p);
    const bold = title || all(p, 'b').some(e => attr(e, 'val') !== '0');
    context.font = `${bold ? 'bold ' : ''}${size}px ${FONT}`;
    const measure = s => context.measureText(s).width;
    const lines = noWrap ? [value] : wrap(value, width * .92, measure);
    const align = title ? 'center' : attr(all(p, 'jc')[0], 'val') || 'left';
    return { element: p, value, size, line, bold, align, lines, height: lines.length * line, overflow: noWrap && measure(value) > width * .92 };
  }
  function detailWidths(table, width, config, ctx, fields) {
    const rows = children(table, 'tr').slice(0, -1);
    ctx.font = `bold ${Math.max(1, Math.floor(config.table * 2) / 2)}px ${FONT}`;
    const measure = value => Math.max(...String(value).split('\n').map(line => ctx.measureText(line).width));
    const headers = children(rows[0], 'tc');
    const headerWidths = headers.map(cell => measure(cellText(cell)) / .92 + config.pad * 2 + 2);
    const longest = headerWidths.map((min, col) => Math.max(min, ...rows.slice(1).map(row => measure(cellText(children(row, 'tc')[col])) / .92 + config.pad * 2 + 2)));
    // Single-line fields reserve their full contents; total/paid columns receive no spare width.
    const compact = new Set(fields.flatMap((field, col) => SINGLE_LINE_FIELDS.has(field) || ['合同总金额', '已付金额'].includes(field) ? [col] : []));
    const minimum = headerWidths.map((min, col) => compact.has(col) ? longest[col] : min);
    const demand = minimum.map((min, col) => compact.has(col) ? 0 : Math.sqrt(Math.max(0, longest[col] - min)));
    const base = minimum.reduce((a, b) => a + b, 0), total = demand.reduce((a, b) => a + b, 0);
    if (base >= width) return minimum;
    return minimum.map((v, i) => v + (width - base) * (total ? demand[i] / total : compact.has(i) ? 0 : 1 / (minimum.length - compact.size)));
  }
  function measureLayout(filled, config) {
    const ctx = document.createElement('canvas').getContext('2d');
    const width = PAGE.width - config.mx * 2, blocks = [], overflowFields = new Set();
    const detailFields = ['序号', ...filled.fields];
    let height = 0, tableIndex = 0, paragraphIndex = 0;
    for (const el of filled.body.children) {
      if (el.localName === 'p') {
        const footer = paragraphIndex >= 3;
        const title = paragraphIndex++ === 0;
        const size = title ? config.body * 1.5 : footer ? config.footer + 1 : config.body;
        const line = title ? config.bodyLine * 1.5 : footer ? config.footerLine + 1 : config.bodyLine;
        const p = paragraphModel(el, size, line, width, ctx, title);
        const gap = footer ? line * .2 : config.bodyLine * .4;
        blocks.push({ type: 'p', ...p, gap }); height += p.height + gap;
      } else if (el.localName === 'tbl') {
        const tableConfig = tableIndex === 1 ? { ...config, table: config.detail, tableLine: config.detailLine }
          : tableIndex >= 2 ? { ...config, table: config.footer, tableLine: config.footerLine } : config;
        const raw = children(children(el, 'tblGrid')[0], 'gridCol').map(e => Number(attr(e, 'w')));
        const sum = raw.reduce((a, b) => a + b, 0), grid = tableIndex === 1 ? config.detailGrid || detailWidths(el, width, tableConfig, ctx, detailFields) : raw.map(w => width * w / sum);
        if (tableIndex === 1 && grid.reduce((n,w) => n + w, 0) > width + .01) for (const field of detailFields) if (SINGLE_LINE_FIELDS.has(field)) overflowFields.add(field);
        const rows = children(el, 'tr').map(row => {
          let col = 0;
          const cells = children(row, 'tc').map(cell => {
            const span = Number(attr(all(cell, 'gridSpan')[0], 'val') || 1);
            const field = detailFields[col];
            const noWrap = tableIndex === 1 && SINGLE_LINE_FIELDS.has(field) && span === 1;
            const cw = grid.slice(col, col + span).reduce((a, b) => a + b, 0); col += span;
            const ps = children(cell, 'p').map(p => paragraphModel(p, tableConfig.table, tableConfig.tableLine, cw - config.pad * 2, ctx, false, noWrap));
            if (ps.some(p => p.overflow)) overflowFields.add(field);
            const fill = attr(all(cell, 'shd')[0], 'fill');
            return { element: cell, span, width: cw, noWrap, ps, height: ps.reduce((a, p) => a + p.height, 0), fill: fill && /^[0-9a-f]{6}$/i.test(fill) ? '#' + fill : '#ffffff' };
          });
          const minimum = tableIndex >= 2 ? tableConfig.tableLine * 1.1 : tableConfig.tableLine;
          const contentHeight = Math.max(minimum, ...cells.map(c => c.height)) + config.pad * 2 + tableConfig.tableLine * .15;
          // Word adds border geometry outside the minimum trHeight. Account for it
          // in the page budget, rather than applying the allowance twice to the row.
          return { element: row, cells, contentHeight, height: contentHeight + 1.2 };
        });
        const th = rows.reduce((a, r) => a + r.height, 0);
        blocks.push({ type: 'table', element: el, grid, rows, height: th }); height += th;
        tableIndex++;
      }
    }
    return { doc: filled.doc, domBody: filled.body, ...config, blocks, width, height, overflowFields: [...overflowFields] };
  }
  async function layout(template, group) {
    await document.fonts.ready;
    let config = { body: 12, table: 11, bodyLine: 15, tableLine: 14, detail: 9, detailLine: 11.5,
      footer: 7.5, footerLine: 9, mx: PRINT_MARGIN, my: PRINT_MARGIN, pad: 1.4 };
    const fits = result => !result.overflowFields.length && result.height <= PAGE.height - result.my * 2 - 24;
    function page(start, end, final = true) {
      const filled = fill(template, { ...group, rows: group.rows.slice(start, end) }, start);
      if (!final) {
        const tables = children(filled.body, 'tbl');
        children(tables[1], 'tr').at(-1).remove();
        tables.slice(2).forEach(t => t.remove());
        children(filled.body, 'p').slice(3).forEach(p => p.remove());
      }
      return measureLayout(filled, config);
    }
    let result = page(0, group.rows.length);
    if (fits(result)) return [result];
    // Compact supporting sections first; detail text never drops below 8 pt.
    config = { ...config, body: 11, bodyLine: 13.5, table: 10, tableLine: 12.5, footer: 6.5, footerLine: 8, pad: 1 };
    for (const detail of [9, 8.5, 8]) {
      config = { ...config, detail, detailLine: detail + 2.5 };
      result = page(0, group.rows.length);
      if (fits(result)) return [result];
    }
    if (result.overflowFields.length) throw new Error(`付款明细的${result.overflowFields.join('、')}内容过长，8 磅仍无法单行排入 A4。请缩短对应内容后重新生成；未截断内容。`);
    // Fixed columns keep continuation pages aligned and page-height search monotonic.
    config = { ...config, detailGrid: result.blocks.filter(b => b.type === 'table')[1].grid };
    const pages = [];
    for (let start = 0; start < group.rows.length;) {
      result = page(start, group.rows.length);
      if (fits(result)) { pages.push(result); break; }
      // Keep at least one detail with the final total, approval and settlement sections.
      let low = start + 1, high = group.rows.length - 1, end = start, best;
      while (low <= high) {
        const mid = Math.floor((low + high) / 2), candidate = page(start, mid, false);
        if (fits(candidate)) { end = mid; best = candidate; low = mid + 1; }
        else high = mid - 1;
      }
      if (!best) throw new Error(`${group.subject}：第 ${group.rows[start]._row || start + 1} 行明细或模板内容过长，无法以清晰字号排入 A4，请缩短单条内容或调整模板后重试`);
      pages.push(best); start = end;
    }
    // The date line has ample room for a page marker without changing row heights.
    pages.forEach((p, i) => {
      const date = p.blocks.filter(b => b.type === 'p')[1];
      date.value += `    （第 ${i + 1} / ${pages.length} 页）`;
      date.lines = [date.value];
    });
    return pages;
  }
  function styleParagraph(p) {
    const el = p.element, doc = el.ownerDocument;
    putText(el, p.lines.join('\n'));
    const pp = prop(el, 'pPr');
    remove(pp, ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'sectPr', 'tabs', 'ind', 'contextualSpacing']);
    prop(pp, 'spacing', { before: 0, after: 0, line: Math.ceil(p.line * 20), lineRule: 'exact' });
    prop(pp, 'snapToGrid', { val: 0 }); prop(pp, 'widowControl', { val: 0 });
    prop(pp, 'jc', { val: ['center', 'right'].includes(p.align) ? p.align : 'left' });
    // OOXML size is half-points. Round down so the measured line remains safe.
    const half = Math.max(2, Math.floor(p.size * 2));
    for (const r of children(el, 'r')) {
      const rp = prop(r, 'rPr');
      remove(rp, ['rStyle', 'sz', 'szCs', 'rFonts', 'spacing', 'position', 'w', 'color', 'b', 'bCs']);
      rp.append(node(doc, 'rFonts', { ascii: 'SimSun', hAnsi: 'SimSun', eastAsia: '宋体', cs: 'SimSun' }));
      rp.append(node(doc, 'sz', { val: half }), node(doc, 'szCs', { val: half }), node(doc, 'color', { val: '000000' }));
      if (p.bold) rp.append(node(doc, 'b'));
    }
  }
  function applyLayout(result) {
    const doc = result.doc;
    for (const b of result.blocks) {
      if (b.type === 'p') {
        styleParagraph(b);
        prop(prop(b.element, 'pPr'), 'spacing', { after: Math.ceil(b.gap * 20) });
        continue;
      }
      const tp = prop(b.element, 'tblPr');
      remove(tp, ['tblpPr', 'tblInd', 'tblCellSpacing']);
      prop(tp, 'tblW', { w: Math.floor(result.width * 20), type: 'dxa' });
      prop(tp, 'tblLayout', { type: 'fixed' }); prop(tp, 'jc', { val: 'left' });
      const borders = prop(tp, 'tblBorders');
      borders.replaceChildren();
      for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) {
        borders.append(node(doc, side, { val: 'single', sz: BORDER_WIDTH * 8, color: '000000', space: 0 }));
      }
      const margins = prop(tp, 'tblCellMar');
      for (const side of ['top', 'left', 'bottom', 'right']) prop(margins, side, { w: Math.floor(result.pad * 20), type: 'dxa' });
      children(children(b.element, 'tblGrid')[0], 'gridCol').forEach((c, i) => c.setAttributeNS(W, 'w:w', Math.floor(b.grid[i] * 20)));
      for (const row of b.rows) {
        // Template row margins must not override the padding used by measurement.
        for (const exception of children(row.element, 'tblPrEx')) remove(exception, ['tblCellMar', 'tblBorders']);
        const rp = prop(row.element, 'trPr'); remove(rp, ['trHeight']);
        prop(rp, 'cantSplit');
        // Word adds cell margins to the minimum row height; count padding only once.
        prop(rp, 'trHeight', { val: Math.ceil((row.contentHeight - result.pad * 2) * 20), hRule: 'atLeast' });
        for (const cell of row.cells) {
          const cp = prop(cell.element, 'tcPr'); remove(cp, ['tcMar', 'noWrap', 'tcFitText', 'tcBorders']);
          if (cell.noWrap) prop(cp, 'noWrap');
          prop(cp, 'tcW', { w: Math.floor(cell.width * 20), type: 'dxa' });
          prop(cp, 'vAlign', { val: 'center' });
          cell.ps.forEach(styleParagraph);
        }
      }
    }
    const section = children(result.domBody, 'sectPr')[0];
    prop(section, 'pgSz', { w: 16838, h: 11906, orient: 'landscape' });
    prop(section, 'pgMar', { top: Math.round(result.my * 20), bottom: Math.round(result.my * 20), left: Math.round(result.mx * 20), right: Math.round(result.mx * 20), header: 0, footer: 0, gutter: 0 });
    remove(section, ['docGrid']); prop(section, 'type', { val: 'nextPage' });
    return section;
  }
  async function docx(template, layouts) {
    const doc = parseXml(template.xml), body = all(doc, 'body')[0];
    body.replaceChildren();
    layouts.forEach((l, i) => {
      const section = applyLayout(l);
      for (const block of l.blocks) body.append(doc.importNode(block.element, true));
      if (i < layouts.length - 1) {
        const p = node(doc, 'p'), pp = node(doc, 'pPr');
        pp.append(node(doc, 'spacing', { before: 0, after: 0, line: 20, lineRule: 'exact' }), doc.importNode(section, true));
        p.append(pp); body.append(p);
      } else body.append(doc.importNode(section, true));
    });
    const zip = await JSZip.loadAsync(template.bytes);
    zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
  }
  function canvas(result, resolution = 3) {
    const c = document.createElement('canvas');
    c.width = Math.ceil(PAGE.width * resolution); c.height = Math.ceil(PAGE.height * resolution);
    const ctx = c.getContext('2d'); ctx.scale(resolution, resolution);
    ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, PAGE.width, PAGE.height);
    ctx.textBaseline = 'alphabetic';
    function drawP(p, x, y, width) {
      ctx.fillStyle = '#000000'; ctx.font = `${p.bold ? 'bold ' : ''}${p.size}px ${FONT}`;
      p.lines.forEach((s, i) => {
        const w = ctx.measureText(s).width;
        const shift = p.align === 'center' ? (width - w) / 2 : p.align === 'right' ? width - w : 0;
        ctx.fillText(s, x + shift, y + i * p.line + (p.line - p.size) / 2 + p.size * .85);
      });
    }
    let y = result.my;
    for (const b of result.blocks) {
      if (b.type === 'p') { drawP(b, result.mx, y, result.width); y += b.height + b.gap; continue; }
      const top = y;
      for (const row of b.rows) {
        let x = result.mx;
        for (const cell of row.cells) {
          ctx.fillStyle = cell.fill; ctx.fillRect(x, y, cell.width, row.height);
          let py = y + (row.height - cell.height) / 2;
          for (const p of cell.ps) { drawP(p, x + result.pad, py, cell.width - 2 * result.pad); py += p.height; }
          x += cell.width;
        }
        y += row.height;
      }
      // Draw borders last: the next cell's fill must not erase half the shared stroke.
      let by = top;
      ctx.strokeStyle = '#000000'; ctx.lineWidth = BORDER_WIDTH;
      ctx.beginPath();
      for (const row of b.rows) {
        let x = result.mx;
        ctx.moveTo(x, by); ctx.lineTo(x + result.width, by);
        ctx.moveTo(x, by); ctx.lineTo(x, by + row.height);
        for (const cell of row.cells) {
          x += cell.width;
          ctx.moveTo(x, by); ctx.lineTo(x, by + row.height);
        }
        by += row.height;
      }
      ctx.moveTo(result.mx, by); ctx.lineTo(result.mx + result.width, by);
      ctx.stroke();
    }
    if (y > PAGE.height - result.my) throw new Error('页面溢出，已停止生成');
    return c;
  }
  async function pdf(layouts) {
    const pdf = await PDFLib.PDFDocument.create();
    pdf.setTitle('付款申请单'); pdf.setCreator('供应链数据清洗');
    for (const l of layouts) {
      const image = await pdf.embedPng(canvas(l, 300 / 72).toDataURL('image/png'));
      const page = pdf.addPage([PAGE.width, PAGE.height]);
      page.drawImage(image, { x: 0, y: 0, width: PAGE.width, height: PAGE.height });
    }
    return new Blob([await pdf.save()], { type: 'application/pdf' });
  }
  window.PaymentDocument = { readTemplate, layout, docx, pdf, canvas, paragraphText, cellText };
})();
